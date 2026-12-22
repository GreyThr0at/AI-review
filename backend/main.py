#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FastAPI 主服务入口 (V2 插件化装配版)：
- 100% 兼容 V1 全部 14 个既有 REST / SSE 路由及事件格式；
- 通过 PluginRegistry 动态派发 SWRA / SWI 解析器、规则包、推理流水线与 L5 导出器；
- 集成 SQLite 持久化（会话、誤指摘+驳回理由、分片级断点续审）、夜间时间窗调度与一键导出全库纯文本 .xlsx。
"""

import asyncio
from contextlib import asynccontextmanager
import json
import logging
import os
import threading
import uuid
from queue import Empty, Queue
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

from backend.config import (
    ALLOWED_EXTENSIONS,
    DB_PATH,
    DEFAULT_SCHEDULE_MODE,
    DOMAIN_SKILLS_DIR,
    FRONTEND_DIR,
    LAYOUT_CHECKLISTS_DIR,
    LOG_ARCHIVE_EXTENSIONS,
    NIGHT_WINDOW_END_HHMM,
    NIGHT_WINDOW_START_HHMM,
    RECORD_TEMPLATE_PATH,
    REVIEW_SKILLS_DIR,
    SERVER_PORT,
    UPLOAD_DIR,
    get_active_model_profile,
    now_cst,
)
from backend.contracts import (
    DocumentStage,
    DomainSkillPack,
    PipelineExecutionContext,
    PointOutItem,
    ReviewResponse,
    ReviewSession,
    ReviewStatus,
    UpdateStatusRequest,
)
from backend.core.checkpoint_store import CheckpointStore
from backend.core.cleanup_manager import start_cleanup_scheduler
from backend.core.feedback_store import FeedbackStore
from backend.core.llm_client import LLMClient
from backend.core.rate_controller import RateController
from backend.core.registry import PluginRegistry
from backend.database import DatabaseManager
from backend.exceptions import (
    AIReviewBaseError,
    SkillPackNotFoundError,
    WindowPausedInterrupt,
)
from backend.plugins.exporters.l5_excel_exporter import L5ExcelExporter
# [SWI一時無効化：将来モデルがログ解析に対応した際にコメント解除]
# from backend.plugins.parsers.swi_legacy_parser import SWILegacyParser
from backend.plugins.parsers.swra_openpyxl_parser import SWRAOpenpyxlParser
# [SWI一時無効化：将来モデルがログ解析に対応した際にコメント解除]
# from backend.plugins.pipelines.swi_legacy_pipeline import SWILegacyPipeline
from backend.plugins.pipelines.swra_pipeline import SWRAReviewPipeline
from backend.plugins.skills.domain_skill_provider import DomainSkillProvider
from backend.plugins.skills.legacy_skill_provider import (
    batch_dir_for,
    generate_review_number,
    generate_skills_from_records,
    load_latest_legacy_skills,
    load_legacy_skills,
    verify_generated_skills,
)
# [SWI一時無効化：将来モデルがログ解析に対応した際にコメント解除]
# from backend.tools.swi_legacy_core import list_swi_sheets_from_bytes

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
)
logger = logging.getLogger(__name__)

MAX_FINISHED_TASKS = 30
MAX_FINISHED_SKILL_TASKS = 15


def _safe_filename(raw_name: str, fallback_ext: str = ".xlsx") -> str:
    """剥离客户端上传文件名中的任意目录层级，彻底阻断路径穿越覆写。"""
    cleaned = os.path.basename((raw_name or "").replace("\\", "/")).strip()
    if not cleaned or cleaned in (".", ".."):
        return f"upload_{uuid.uuid4().hex[:8]}{fallback_ext}"
    return cleaned


def _rel_upload_key(file_path: str, upload_root: str) -> str:
    """生成相对于 upload_dir 的正斜杠相对路径键（用于子目录隔离存储与安全下载）。"""
    rel = os.path.relpath(os.path.abspath(file_path), os.path.abspath(upload_root))
    return rel.replace("\\", "/")


def _record_display_name(path: str) -> str:
    name = os.path.basename(path)
    if name.startswith("rec") and "_" in name:
        prefix, rest = name.split("_", 1)
        if prefix[3:].isdigit():
            return rest
    return name


def create_app(
    db_path: str = DB_PATH,
    upload_dir: str = UPLOAD_DIR,
    domain_skills_dir: str = DOMAIN_SKILLS_DIR,
    layout_checklists_dir: str = LAYOUT_CHECKLISTS_DIR,
    review_skills_dir: str = REVIEW_SKILLS_DIR,
    frontend_dir: str = FRONTEND_DIR,
    template_path: str = RECORD_TEMPLATE_PATH,
    llm_client: Optional[LLMClient] = None,
    rate_controller: Optional[RateController] = None,
    enable_background_schedulers: bool = True,
) -> FastAPI:
    """工厂方法构建装配完备的 FastAPI 应用（便于本机生产运行与离线端到端测试隔离）。"""
    os.makedirs(upload_dir, exist_ok=True)
    os.makedirs(review_skills_dir, exist_ok=True)

    profile = get_active_model_profile()
    db_manager = DatabaseManager(db_path=db_path)
    feedback_store = FeedbackStore(db_manager)
    checkpoint_store = CheckpointStore(db_manager)
    rc = rate_controller or RateController(profile=profile)
    client = llm_client or LLMClient(profile=profile, rate_controller=rc)

    # ---- 装配四大插件槽位 ----
    skill_provider = DomainSkillProvider(
        domain_skills_dir=domain_skills_dir,
        layout_checklists_dir=layout_checklists_dir,
        feedback_store=feedback_store,
    )
    registry = PluginRegistry()
    # [SWI一時無効化：現在モデルがログ解析未対応のため一時コメントアウト。将来再開時に解除]
    # registry.register_parser(SWILegacyParser(), priority_first=True)
    registry.register_parser(SWRAOpenpyxlParser())
    registry.set_skill_provider(skill_provider)
    registry.register_pipeline(
        SWRAReviewPipeline(
            llm_client=client,
            skill_provider=skill_provider,
            rate_controller=rc,
            checkpoint_store=checkpoint_store,
        )
    )
    # [SWI一時無効化：将来再開時に解除]
    # registry.register_pipeline(
    #     SWILegacyPipeline(
    #         llm_client=client,
    #         rate_controller=rc,
    #         checkpoint_store=checkpoint_store,
    #     )
    # )
    registry.set_exporter(L5ExcelExporter(template_path=template_path, llm_client=client))

    scheduler_stop_event = threading.Event()
    tasks_lock = threading.Lock()
    review_tasks: Dict[str, Dict[str, Any]] = {}
    skill_tasks: Dict[str, Dict[str, Any]] = {}

    @asynccontextmanager
    async def _lifespan(_app: FastAPI):
        if enable_background_schedulers:
            start_cleanup_scheduler()
            threading.Thread(
                target=_night_scheduler_loop,
                name="night-window-watcher",
                daemon=True,
            ).start()
        try:
            yield
        finally:
            scheduler_stop_event.set()

    app = FastAPI(
        title="AI 帳票レビューシステム V2",
        description="プラグイン拡張型 SWRA 自動レビュー・品質フィードバック基盤",
        version="2.0.0",
        lifespan=_lifespan,
    )
    app.add_middleware(
        CORSMiddleware,
        allow_origins=["*"],
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )

    if os.path.isdir(frontend_dir):
        @app.middleware("http")
        async def static_no_cache(request: Request, call_next):
            response = await call_next(request)
            if request.url.path.startswith("/static/"):
                response.headers["Cache-Control"] = "no-cache"
            return response

        app.mount("/static", StaticFiles(directory=frontend_dir), name="static")

    # 挂载核心引用以便测试与调试
    app.state.db_manager = db_manager
    app.state.feedback_store = feedback_store
    app.state.checkpoint_store = checkpoint_store
    app.state.registry = registry
    app.state.rate_controller = rc
    app.state.llm_client = client
    app.state.review_tasks = review_tasks

    def _cleanup_finished_mem_tasks() -> None:
        finished = [
            rid for rid, t in review_tasks.items()
            if t.get("status") in ("completed", "error", "cancelled")
        ]
        if len(finished) <= MAX_FINISHED_TASKS:
            return
        finished.sort(key=lambda rid: review_tasks[rid].get("created_at", ""))
        for rid in finished[: len(finished) - MAX_FINISHED_TASKS]:
            review_tasks.pop(rid, None)

    def _resolve_group_skills(
        group: Dict[str, Any],
        default_skills: List[DomainSkillPack],
    ) -> List[DomainSkillPack]:
        if group.get("skills"):
            return group["skills"]
        domain_ids = group.get("domain_ids") or []
        if domain_ids:
            try:
                return skill_provider.load_domain_packs(domain_ids)
            except SkillPackNotFoundError:
                pass
        return default_skills

    def _finalize_file_groups(file_groups: List[Dict[str, Any]], default_skills: List[DomainSkillPack]) -> int:
        total = 0
        for g in file_groups:
            g_skills = _resolve_group_skills(g, default_skills)
            g["skills"] = g_skills
            pipeline = registry.get_pipeline(g["stage"])
            steps = pipeline.calculate_total_steps(g["parse_result"], g_skills)
            g["total_steps"] = steps
            total += steps
        return total

    def _create_review_task(
        review_id: str,
        file_groups: List[Dict[str, Any]],
        uploaded_filenames: List[str],
        skills: List[DomainSkillPack],
        thinking_enabled: bool,
        schedule_mode: str,
        skill_review_number: Optional[str] = None,
        status: str = "pending",
        skill_task_id: Optional[str] = None,
        review_number: Optional[str] = None,
        skill_record_dirs: Optional[Dict[int, str]] = None,
    ) -> None:
        total_steps = sum(g.get("total_steps", 0) for g in file_groups)
        first_skills = file_groups[0].get("skills") or skills
        skill_names = [s.display_name for s in first_skills]
        parallel_workers = max(1, min(rc.current_concurrency_limit(), max(1, total_steps)))

        review_tasks[review_id] = {
            "queue": Queue(),
            "file_groups": file_groups,
            "filenames": uploaded_filenames,
            "status": status,
            "schedule_mode": schedule_mode,
            "result": None,
            "created_at": now_cst().isoformat(),
            "total_steps": total_steps,
            "num_files": len(file_groups),
            "current_file_index": 0,
            "num_chunks": len(file_groups[0]["parse_result"].chunks),
            "file_total_steps": file_groups[0].get("total_steps", 0),
            "file_completed_steps": 0,
            "num_skills": max(1, len(first_skills)),
            "skill_names": skill_names,
            "current_file_skill_names": skill_names,
            "parallel_workers": parallel_workers,
            "completed_steps": 0,
            "skills_progress": [],
            "points": [],
            "chunk_errors": 0,
            "file_results": [],
            "session_id": None,
            "record_excel_filename": None,
            "record_excel_filename_cn": None,
            "error_message": None,
            "cancel_event": threading.Event(),
            "has_swi_files": any(g.get("is_swi") for g in file_groups),
            "current_file_is_swi": file_groups[0].get("is_swi", False),
            "log_filenames": [g.get("log_filename") for g in file_groups if g.get("log_filename")],
            "skills": skills,
            "skill_review_number": skill_review_number,
            "skill_task_id": skill_task_id,
            "review_number": review_number,
            "skill_record_dirs": skill_record_dirs or {},
            "thinking_enabled": thinking_enabled,
            "_worker_active": False,
        }

        payload = {
            "filenames": uploaded_filenames,
            "files_meta": [
                {
                    "filename": g["filename"],
                    "save_path": g["save_path"],
                    "output_dir": g.get("output_dir"),
                    "stage": g["stage"].value,
                    "domain_ids": g.get("domain_ids", []),
                    "log_save_path": g.get("log_save_path"),
                    "log_filename": g.get("log_filename"),
                    "selected_sheets": g.get("selected_sheets"),
                }
                for g in file_groups
            ],
            "skill_review_number": skill_review_number,
            "file_results": [],
        }
        review_tasks[review_id]["_checkpoint_payload"] = payload

        checkpoint_store.upsert_task(
            review_id=review_id,
            review_number=review_number or "",
            status=status,
            schedule_mode=schedule_mode,
            thinking_enabled=thinking_enabled,
            payload=payload,
            total_steps=total_steps,
            completed_steps=0,
        )

    def _persist_task_payload(review_id: str) -> None:
        task = review_tasks.get(review_id)
        if not task:
            return
        payload = dict(task.get("_checkpoint_payload") or {})
        payload["file_results"] = list(task.get("file_results") or [])
        task["_checkpoint_payload"] = payload
        checkpoint_store.upsert_task(
            review_id=review_id,
            review_number=task.get("review_number") or "",
            status=task.get("status", "running"),
            schedule_mode=task.get("schedule_mode", "immediate"),
            thinking_enabled=bool(task.get("thinking_enabled", True)),
            payload=payload,
            total_steps=int(task.get("total_steps", 0) or 0),
            completed_steps=int(task.get("completed_steps", 0) or 0),
            error_message=task.get("error_message"),
        )

    def _hydrate_task_file_groups(task: Dict[str, Any]) -> None:
        """重启恢复后按需从持久化 payload 中的文件路径重新解析构建 file_groups。"""
        if task.get("file_groups"):
            return
        payload = task.get("_checkpoint_payload") or {}
        files_meta = payload.get("files_meta") or []
        if not files_meta:
            raise RuntimeError("断点恢复元数据缺失（files_meta が空です）")

        used_skill_num = task.get("skill_review_number")
        default_skills: List[DomainSkillPack] = []
        if used_skill_num:
            bdir = batch_dir_for(used_skill_num, review_skills_dir)
            default_skills = load_legacy_skills(bdir)
        if not default_skills:
            try:
                default_skills = skill_provider.load_domain_packs(skill_provider.match_domains_by_filename(""))
            except SkillPackNotFoundError:
                default_skills, _ = load_latest_legacy_skills(review_skills_dir)

        rebuilt_groups: List[Dict[str, Any]] = []
        for idx, fm in enumerate(files_meta):
            fname = fm["filename"]
            spath = fm["save_path"]
            if not os.path.isfile(spath):
                raise FileNotFoundError(f"断点续审所需的原上传文件不存在: {fname}")
            parser = registry.resolve_parser(fname, spath)
            parse_opts = {
                "selected_sheets": fm.get("selected_sheets"),
                "log_zip_path": fm.get("log_save_path"),
            }
            pres = parser.parse(spath, fname, chunk_max_chars=profile.chunk_max_chars, options=parse_opts)
            dids = fm.get("domain_ids") or (
                skill_provider.match_domains_by_filename(fname) if parser.stage != DocumentStage.swi else []
            )
            g_dict: Dict[str, Any] = {
                "filename": fname,
                "save_path": spath,
                "output_dir": fm.get("output_dir") or os.path.dirname(spath),
                "stage": parser.stage,
                "is_swi": parser.stage == DocumentStage.swi,
                "parse_result": pres,
                "num_chunks": len(pres.chunks),
                "total_steps": 0,
                "log_filename": fm.get("log_filename"),
                "log_save_path": fm.get("log_save_path"),
                "selected_sheets": fm.get("selected_sheets"),
                "domain_ids": dids,
            }
            if used_skill_num and default_skills:
                g_dict["skills"] = default_skills
            rebuilt_groups.append(g_dict)

        total_steps = _finalize_file_groups(rebuilt_groups, default_skills)
        first_skills = rebuilt_groups[0].get("skills") or default_skills
        task["file_groups"] = rebuilt_groups
        task["skills"] = default_skills
        task["total_steps"] = total_steps
        task["num_chunks"] = rebuilt_groups[0]["num_chunks"]
        task["file_total_steps"] = rebuilt_groups[0].get("total_steps", 0)
        task["num_skills"] = max(1, len(first_skills))
        task["skill_names"] = [s.display_name for s in first_skills]
        task["current_file_skill_names"] = task["skill_names"]
        task["parallel_workers"] = max(1, min(rc.current_concurrency_limit(), max(1, total_steps)))

    def _rehydrate_tasks_from_db_on_startup() -> None:
        """进程启动时从 SQLite task_checkpoints 恢复未完结任务；意外中断的 running/pending 自动转为 paused_window。"""
        saved_rows = checkpoint_store.list_tasks(
            statuses=["paused_window", "scheduled_night", "running", "pending"]
        )
        for row in saved_rows:
            rid = row["review_id"]
            payload = row.get("payload") or {}
            files_meta = payload.get("files_meta") or []
            if not files_meta:
                continue
            raw_status = row["status"]
            eff_status = "paused_window" if raw_status in ("running", "pending") else raw_status
            if eff_status != raw_status:
                checkpoint_store.update_task_status(rid, eff_status)

            restored_points: List[Dict[str, Any]] = []
            seen_pids = set()
            for f_idx, fm in enumerate(files_meta):
                for p_stage in ("pass1", "cross_row", "swi_case"):
                    done_map = checkpoint_store.get_completed_chunks(rid, f_idx, p_stage)
                    for pts in done_map.values():
                        for pt in pts:
                            if pt.id in seen_pids:
                                continue
                            seen_pids.add(pt.id)
                            pd = pt.model_dump(mode="json")
                            pd["file_name"] = fm.get("filename", "")
                            pd["_file_index"] = f_idx
                            restored_points.append(pd)

            fnames = payload.get("filenames") or [fm.get("filename", "") for fm in files_meta]
            review_tasks[rid] = {
                "queue": Queue(),
                "file_groups": None,
                "filenames": fnames,
                "status": eff_status,
                "schedule_mode": row.get("schedule_mode") or "immediate",
                "result": (
                    {
                        "type": "paused_window",
                        "status": eff_status,
                        "message": "サーバー再起動により一時停止状態で復元されました（断点保存済み）。",
                    }
                    if eff_status in ("paused_window", "scheduled_night")
                    else None
                ),
                "created_at": row.get("created_at") or now_cst().isoformat(),
                "total_steps": int(row.get("total_steps") or 0),
                "num_files": max(1, len(files_meta)),
                "current_file_index": 0,
                "num_chunks": 0,
                "file_total_steps": int(row.get("total_steps") or 0) if len(files_meta) == 1 else 0,
                "file_completed_steps": int(row.get("completed_steps") or 0) if len(files_meta) == 1 else 0,
                "num_skills": 1,
                "skill_names": [],
                "current_file_skill_names": [],
                "parallel_workers": 1,
                "completed_steps": int(row.get("completed_steps") or 0),
                "skills_progress": [],
                "points": restored_points,
                "chunk_errors": 0,
                "file_results": list(payload.get("file_results") or []),
                "session_id": None,
                "record_excel_filename": None,
                "record_excel_filename_cn": None,
                "error_message": row.get("error_message"),
                "cancel_event": threading.Event(),
                "has_swi_files": False,
                "current_file_is_swi": False,
                "log_filenames": [fm.get("log_filename") for fm in files_meta if fm.get("log_filename")],
                "skills": [],
                "skill_review_number": payload.get("skill_review_number"),
                "skill_task_id": None,
                "review_number": row.get("review_number") or None,
                "skill_record_dirs": {},
                "thinking_enabled": bool(row.get("thinking_enabled", True)),
                "_checkpoint_payload": payload,
                "_worker_active": False,
            }

    _rehydrate_tasks_from_db_on_startup()

    def _try_launch_review_worker(
        review_id: str,
        thread_prefix: str = "review",
        force_immediate: bool = False,
    ) -> bool:
        """加锁启动单实例审查工作线程，杜绝手动 Resume 与夜间守护线程并发重入。"""
        with tasks_lock:
            task = review_tasks.get(review_id)
            if task is None or task.get("_worker_active"):
                return False
            if force_immediate:
                task["schedule_mode"] = "immediate"
                task["status"] = "running"
                checkpoint_store.update_task_status(review_id, "running", schedule_mode="immediate")
            task["result"] = None
            task["_worker_active"] = True

        threading.Thread(
            target=_execute_review,
            args=(review_id,),
            name=f"{thread_prefix}-{review_id[:8]}",
            daemon=True,
        ).start()
        return True

    def _execute_review(review_id: str) -> None:
        task = review_tasks[review_id]
        task_queue: Queue = task["queue"]
        cancel_event: threading.Event = task["cancel_event"]
        thinking_enabled = task["thinking_enabled"]
        schedule_mode = task.get("schedule_mode", "immediate")
        uploaded_filenames = task["filenames"]

        try:
            # 夜间时间窗门控检查：尚未进入夜间窗口时优雅挂起
            if rc.should_pause(schedule_mode):
                task["status"] = "scheduled_night"
                checkpoint_store.update_task_status(review_id, "scheduled_night")
                paused_init = {
                    "type": "paused_window",
                    "status": "scheduled_night",
                    "message": f"夜間ウィンドウ（{NIGHT_WINDOW_START_HHMM}〜{NIGHT_WINDOW_END_HHMM}）待機中です。",
                }
                task["result"] = paused_init
                task_queue.put(paused_init)
                return

            _hydrate_task_file_groups(task)
            file_groups = task["file_groups"]
            default_skills = task["skills"]
            total_steps = task["total_steps"]

            if task["status"] in ("pending", "waiting_skills", "scheduled_night", "paused_window"):
                task["status"] = "running"
                task["result"] = None
                checkpoint_store.update_task_status(review_id, "running")

            first_skills = _resolve_group_skills(file_groups[0], default_skills)
            task_queue.put(
                {
                    "type": "review_start",
                    "skill_names": [s.display_name for s in first_skills],
                    "num_chunks": len(file_groups[0]["parse_result"].chunks),
                    "file_total_steps": file_groups[0].get("total_steps", 0),
                    "parallel_workers": task["parallel_workers"],
                    "is_swi": file_groups[0].get("is_swi", False),
                    "total_steps": total_steps,
                    "num_files": len(file_groups),
                    "filenames": uploaded_filenames,
                    "skill_review_number": task.get("skill_review_number"),
                    "review_number": task.get("review_number"),
                }
            )

            overall_completed = 0
            num_files = len(file_groups)
            completed_file_indices = {r["file_index"] for r in task["file_results"] if r.get("session_id")}

            for file_index, group in enumerate(file_groups):
                if cancel_event.is_set():
                    break
                if file_index in completed_file_indices:
                    overall_completed += group.get("total_steps", 0)
                    continue

                # 断点续审重跑当前未完结文件前，清理该文件此前残留的半程内存指摘与旧失败记录，防止重复叠加
                task["points"] = [p for p in task["points"] if p.get("_file_index") != file_index]
                task["file_results"] = [r for r in task["file_results"] if r.get("file_index") != file_index]
                seen_file_point_ids = {p.get("id") for p in task["points"] if p.get("id")}

                filename = group["filename"]
                parse_result = group["parse_result"]
                file_total = group.get("total_steps", 0)
                offset = overall_completed
                file_skills = _resolve_group_skills(group, default_skills)
                pipeline = registry.get_pipeline(group["stage"])

                task["current_file_index"] = file_index
                task["num_chunks"] = len(parse_result.chunks)
                task["file_total_steps"] = file_total
                task["file_completed_steps"] = 0
                task["current_file_is_swi"] = group.get("is_swi", False)
                task["current_file_skill_names"] = [s.display_name for s in file_skills]

                task_queue.put(
                    {
                        "type": "file_start",
                        "file_index": file_index,
                        "file_total": num_files,
                        "file_name": filename,
                        "file_chunks": len(parse_result.chunks),
                        "file_total_steps": file_total,
                        "overall_step": offset,
                        "overall_total": total_steps,
                        "is_swi": group.get("is_swi", False),
                        "log_filename": group.get("log_filename"),
                        "num_cases": parse_result.raw_workbook_meta.get("num_cases"),
                        "skill_names": [s.display_name for s in file_skills],
                    }
                )

                def progress_cb(
                    step: int,
                    total: int,
                    skill_name: str,
                    chunk_label: str,
                    points_count: int,
                    skills_progress: list = None,
                    _offset=offset,
                    _fi=file_index,
                    _fn=filename,
                    _ft=num_files,
                ):
                    task["completed_steps"] = _offset + step
                    task["file_completed_steps"] = step
                    task["skills_progress"] = skills_progress or []
                    checkpoint_store.update_task_status(
                        review_id,
                        "running",
                        completed_steps=_offset + step,
                    )
                    task_queue.put(
                        {
                            "type": "progress",
                            "step": step,
                            "total": total,
                            "overall_step": _offset + step,
                            "overall_total": total_steps,
                            "file_index": _fi,
                            "file_name": _fn,
                            "file_total": _ft,
                            "skill_name": skill_name,
                            "chunk_label": chunk_label,
                            "points_count": points_count,
                            "skills_progress": skills_progress or [],
                        }
                    )

                def points_cb(
                    points: List[PointOutItem],
                    skill_name: str,
                    chunk_label: str,
                    _fi=file_index,
                    _fn=filename,
                    _seen=seen_file_point_ids,
                ):
                    pdicts = []
                    for p in points:
                        if p.id in _seen:
                            continue
                        _seen.add(p.id)
                        pd = p.model_dump(mode="json")
                        pd["file_name"] = _fn
                        pd["_file_index"] = _fi
                        pdicts.append(pd)
                    if not pdicts:
                        return
                    task["points"].extend(pdicts)
                    task_queue.put(
                        {
                            "type": "points",
                            "points": pdicts,
                            "skill_name": skill_name,
                            "chunk_label": chunk_label,
                            "file_index": _fi,
                            "file_name": _fn,
                            "points_count": len(pdicts),
                        }
                    )

                def error_cb(
                    skill_name: str,
                    chunk_label: str,
                    error_message: str,
                    retry_exhausted: bool,
                    _fn=filename,
                ):
                    task["chunk_errors"] = task.get("chunk_errors", 0) + 1
                    task_queue.put(
                        {
                            "type": "chunk_error",
                            "skill_name": skill_name,
                            "chunk_label": chunk_label,
                            "file_name": _fn,
                            "error_message": error_message,
                            "retry_exhausted": retry_exhausted,
                        }
                    )

                ctx = PipelineExecutionContext(
                    review_id=review_id,
                    file_index=file_index,
                    filename=filename,
                    thinking_enabled=thinking_enabled,
                    schedule_mode=schedule_mode,
                    cancel_event=cancel_event,
                    pause_requested_fn=lambda: rc.should_pause(task.get("schedule_mode", "immediate")),
                    progress_callback=progress_cb,
                    points_callback=points_cb,
                    error_callback=error_cb,
                )

                file_error_message = None
                try:
                    file_points = pipeline.execute(parse_result, file_skills, ctx)
                except WindowPausedInterrupt:
                    task["status"] = "paused_window"
                    checkpoint_store.update_task_status(
                        review_id,
                        "paused_window",
                        completed_steps=task["completed_steps"],
                    )
                    paused_msg = {
                        "type": "paused_window",
                        "status": "paused_window",
                        "message": f"終了時刻（{NIGHT_WINDOW_END_HHMM}）に到達したため一時停止しました（断点保存済み）。",
                    }
                    task["result"] = paused_msg
                    task_queue.put(paused_msg)
                    return
                except Exception as exc:
                    logger.error("文件 %s 审查失败: %s", filename, exc)
                    file_points = []
                    file_error_message = str(exc)

                if cancel_event.is_set():
                    break

                if file_error_message is not None:
                    task["file_results"].append(
                        {
                            "file_index": file_index,
                            "filename": filename,
                            "session_id": None,
                            "record_excel_filename": None,
                            "record_excel_filename_cn": None,
                            "points_count": 0,
                            "error_message": file_error_message,
                        }
                    )
                    task_queue.put(
                        {
                            "type": "file_error",
                            "file_index": file_index,
                            "file_total": num_files,
                            "file_name": filename,
                            "error_message": file_error_message,
                            "message": f"ファイル {filename} のレビューに失敗しました: {file_error_message}",
                        }
                    )
                    overall_completed += file_total
                    task["completed_steps"] = overall_completed
                    continue

                # 导出中日双语【管理L5】Excel 至该审查批次专属隔离子目录（防止同名账票互相覆写）
                exporter = registry.get_exporter()
                record_jp = None
                record_cn = None
                file_out_dir = group.get("output_dir") or os.path.join(
                    upload_dir, task.get("review_number") or review_id
                )
                os.makedirs(file_out_dir, exist_ok=True)
                try:
                    art = exporter.export(
                        points=file_points,
                        source_filename=filename,
                        review_date=now_cst(),
                        output_dir=file_out_dir,
                        generate_chinese=True,
                    )
                    record_jp = _rel_upload_key(art.jp_excel_path, upload_dir)
                    if art.cn_excel_path:
                        record_cn = _rel_upload_key(art.cn_excel_path, upload_dir)
                except Exception as exc:
                    logger.error("导出 L5 Excel 失败 (%s): %s", filename, exc)

                session_id = str(uuid.uuid4())
                chunk_snapshots = {c.chunk_id: c.text_content[:1200] for c in parse_result.chunks}
                for skel in parse_result.sheet_skeletons:
                    chunk_snapshots[f"skeleton_{skel.sheet_name}"] = skel.skeleton_html[:1200]
                session = ReviewSession(
                    id=session_id,
                    files=[filename],
                    points=file_points,
                    record_excel_filename=record_jp,
                    record_excel_filename_cn=record_cn,
                    skill_review_number=task.get("skill_review_number"),
                    review_number=task.get("review_number"),
                    domain_ids=group.get("domain_ids") or [s.domain_id for s in file_skills],
                )
                feedback_store.save_session(session, chunk_snapshots=chunk_snapshots)

                file_res = {
                    "file_index": file_index,
                    "filename": filename,
                    "session_id": session_id,
                    "record_excel_filename": record_jp,
                    "record_excel_filename_cn": record_cn,
                    "points_count": len(file_points),
                    "error_message": None,
                }
                task["file_results"].append(file_res)
                _persist_task_payload(review_id)
                task_queue.put(
                    {
                        "type": "file_complete",
                        "file_index": file_index,
                        "file_total": num_files,
                        "file_name": filename,
                        "session_id": session_id,
                        "record_excel_filename": record_jp,
                        "record_excel_filename_cn": record_cn,
                        "points_count": len(file_points),
                        "message": f"ファイル {filename} のレビューが完了しました（{len(file_points)} 件の指摘）",
                    }
                )
                overall_completed += file_total
                task["completed_steps"] = overall_completed

            if cancel_event.is_set():
                task["status"] = "cancelled"
                checkpoint_store.update_task_status(review_id, "cancelled")
                completed_files = len([r for r in task["file_results"] if r.get("session_id")])
                cancel_res = {
                    "type": "cancelled",
                    "message": f"レビューはキャンセルされました（{completed_files}/{num_files} ファイル完了）",
                }
                task["result"] = cancel_res
                task_queue.put(cancel_res)
                return

            successful = [r for r in task["file_results"] if r.get("session_id")]
            if num_files > 0 and not successful:
                err_summary = "; ".join(
                    r["error_message"] for r in task["file_results"] if r.get("error_message")
                ) or "全ファイルのLLMレビュー呼び出しに失敗しました"
                err_res = {
                    "type": "error",
                    "message": f"レビューに失敗しました: {err_summary}",
                    "files": task["file_results"],
                    "chunk_errors": task.get("chunk_errors", 0),
                }
                task["status"] = "error"
                task["result"] = err_res
                task["error_message"] = err_summary
                checkpoint_store.update_task_status(review_id, "error", error_message=err_summary)
                task_queue.put(err_res)
                return

            total_points_count = sum(r["points_count"] for r in successful)
            rec_btn = successful[0]["record_excel_filename"] if num_files == 1 and successful else None
            rec_btn_cn = successful[0].get("record_excel_filename_cn") if num_files == 1 and successful else None
            last_sid = successful[-1]["session_id"] if successful else None

            result = {
                "type": "complete",
                "session_id": last_sid,
                "total_count": total_points_count,
                "message": f"{num_files} ファイルのレビューが完了しました。合計 {total_points_count} 件の指摘が生成されました。",
                "record_excel_filename": rec_btn,
                "record_excel_filename_cn": rec_btn_cn,
                "files": task["file_results"],
                "chunk_errors": task.get("chunk_errors", 0),
                "skill_review_number": task.get("skill_review_number"),
                "review_number": task.get("review_number"),
            }
            task["status"] = "completed"
            task["result"] = result
            task["session_id"] = last_sid
            task["record_excel_filename"] = rec_btn
            task["record_excel_filename_cn"] = rec_btn_cn
            checkpoint_store.update_task_status(review_id, "completed", completed_steps=total_steps)
            task_queue.put(result)
        except Exception as exc:
            logger.error("Review任务执行异常: %s", exc)
            err_res = {"type": "error", "message": f"レビュー中にエラーが発生しました: {exc}"}
            task["status"] = "error"
            task["result"] = err_res
            task["error_message"] = str(exc)
            checkpoint_store.update_task_status(review_id, "error", error_message=str(exc))
            task_queue.put(err_res)
        finally:
            with tasks_lock:
                task["_worker_active"] = False

    # ================= 夜间窗口自动唤醒守卫线程 =================
    def _night_scheduler_loop() -> None:
        while not scheduler_stop_event.is_set():
            try:
                if rc.is_within_night_window():
                    for rid, t in list(review_tasks.items()):
                        if (
                            t.get("status") in ("scheduled_night", "paused_window")
                            and t.get("schedule_mode") == "night_window"
                            and not t.get("_worker_active")
                        ):
                            _try_launch_review_worker(rid, thread_prefix="night-resume", force_immediate=False)
            except Exception as exc:
                logger.warning("夜间窗口守护线程异常: %s", exc)
            scheduler_stop_event.wait(30)

    # ================= 页面与基础信息路由 =================

    @app.get("/", response_class=HTMLResponse)
    async def index():
        html_path = os.path.join(frontend_dir, "index.html")
        if os.path.isfile(html_path):
            with open(html_path, "r", encoding="utf-8") as fh:
                return fh.read()
        return HTMLResponse("<h1>AI 帳票レビューシステム V2</h1><p>frontend/index.html が見つかりません</p>", status_code=404)

    @app.get("/api/domains")
    async def list_domains():
        return {
            "default_schedule_mode": DEFAULT_SCHEDULE_MODE,
            "night_window": {"start": NIGHT_WINDOW_START_HHMM, "end": NIGHT_WINDOW_END_HHMM},
            "domains": skill_provider.list_available_domains(),
        }

    # ================= 上传与审查流路由 =================

    @app.post("/api/upload")
    async def upload_files(
        files: List[UploadFile] = File(...),
        thinking_enabled: bool = Form(True),
        log_files: List[UploadFile] = File(None),
        log_map: str = Form(""),
        sheet_map: str = Form(""),
        skill_files: List[UploadFile] = File(None),
        skill_map: str = Form(""),
        skill_review_number: str = Form(""),
        domain_map: str = Form(""),
        schedule_mode: str = Form(""),
    ):
        if not files:
            raise HTTPException(status_code=400, detail="ファイルが選択されていません")

        eff_schedule_mode = schedule_mode if schedule_mode in ("immediate", "night_window") else DEFAULT_SCHEDULE_MODE

        def _parse_json_dict(raw_s: str) -> Dict[str, Any]:
            if not raw_s:
                return {}
            try:
                val = json.loads(raw_s)
                return val if isinstance(val, dict) else {}
            except json.JSONDecodeError:
                return {}

        parsed_log_map = {int(k): int(v) for k, v in _parse_json_dict(log_map).items()}
        parsed_sheet_map = {int(k): [str(s) for s in v] for k, v in _parse_json_dict(sheet_map).items() if v}
        parsed_skill_map = {int(k): int(v) for k, v in _parse_json_dict(skill_map).items()}
        parsed_domain_map = {int(k): [str(d) for d in v] for k, v in _parse_json_dict(domain_map).items() if v}

        # 按审查批次号建立独立物理子目录，彻底隔离不同批次上传账票与导出的 L5 报告
        review_number = generate_review_number()
        batch_upload_dir = os.path.join(upload_dir, review_number)
        os.makedirs(batch_upload_dir, exist_ok=True)

        skill_saved_paths: List[str] = []
        if skill_files:
            records_dir = os.path.join(batch_upload_dir, "records")
            os.makedirs(records_dir, exist_ok=True)
            for sf in skill_files:
                if not sf or not sf.filename:
                    continue
                safe_sf = _safe_filename(sf.filename, ".xlsx")
                ext = os.path.splitext(safe_sf)[1].lower()
                if ext not in (".xlsx", ".xlsm"):
                    raise HTTPException(status_code=400, detail=f"ReviewRecordは.xlsx形式のみサポートされています: {safe_sf}")
                content = await sf.read()
                sp = os.path.join(records_dir, f"rec{len(skill_saved_paths)}_{safe_sf}")
                with open(sp, "wb") as fh:
                    fh.write(content)
                skill_saved_paths.append(sp)

        log_infos: List[Dict[str, str]] = []
        if log_files:
            logs_dir = os.path.join(batch_upload_dir, "logs")
            os.makedirs(logs_dir, exist_ok=True)
            for lf in log_files:
                if not lf or not lf.filename:
                    continue
                safe_lf = _safe_filename(lf.filename, ".zip")
                lext = os.path.splitext(safe_lf)[1].lower()
                if lext not in LOG_ARCHIVE_EXTENSIONS:
                    raise HTTPException(status_code=400, detail=f"ログファイルは.zipまたは.7z形式のみサポートされています: {safe_lf}")
                lbytes = await lf.read()
                lpath = os.path.join(logs_dir, f"log{len(log_infos)}_{uuid.uuid4().hex[:6]}_{safe_lf}")
                with open(lpath, "wb") as fh:
                    fh.write(lbytes)
                log_infos.append({"filename": safe_lf, "save_path": lpath})

        file_groups: List[Dict[str, Any]] = []
        uploaded_filenames: List[str] = []
        valid_files = [f for f in files if f and f.filename]
        multi_file_batch = len(valid_files) > 1

        for file in valid_files:
            filename = _safe_filename(file.filename)
            ext = os.path.splitext(filename)[1].lower()
            if ext not in ALLOWED_EXTENSIONS:
                raise HTTPException(status_code=400, detail=f"サポートされていないファイル形式: {ext}")

            f_idx = len(file_groups)
            file_slot_dir = (
                os.path.join(batch_upload_dir, f"f{f_idx}") if multi_file_batch else batch_upload_dir
            )
            os.makedirs(file_slot_dir, exist_ok=True)
            content_bytes = await file.read()
            save_path = os.path.join(file_slot_dir, filename)
            with open(save_path, "wb") as fh:
                fh.write(content_bytes)

            try:
                parser = registry.resolve_parser(filename, save_path)
            except AIReviewBaseError as exc:
                raise HTTPException(status_code=exc.http_status, detail=exc.message) from exc
            is_swi = parser.stage == DocumentStage.swi

            log_path = None
            log_fname = None
            if is_swi and f_idx in parsed_log_map:
                l_idx = parsed_log_map[f_idx]
                if 0 <= l_idx < len(log_infos):
                    log_path = log_infos[l_idx]["save_path"]
                    log_fname = log_infos[l_idx]["filename"]

            parse_opts = {
                "selected_sheets": parsed_sheet_map.get(f_idx),
                "log_zip_path": log_path,
            }
            try:
                parse_res = parser.parse(
                    save_path,
                    filename,
                    chunk_max_chars=profile.chunk_max_chars,
                    options=parse_opts,
                )
            except AIReviewBaseError as exc:
                raise HTTPException(status_code=exc.http_status, detail=exc.message) from exc

            domain_ids = parsed_domain_map.get(f_idx)
            if not domain_ids and not is_swi:
                domain_ids = skill_provider.match_domains_by_filename(filename)

            uploaded_filenames.append(filename)
            file_groups.append(
                {
                    "filename": filename,
                    "save_path": save_path,
                    "output_dir": file_slot_dir,
                    "stage": parser.stage,
                    "is_swi": is_swi,
                    "parse_result": parse_res,
                    "num_chunks": len(parse_res.chunks),
                    "total_steps": 0,
                    "log_filename": log_fname,
                    "log_save_path": log_path,
                    "selected_sheets": parsed_sheet_map.get(f_idx),
                    "skill_record_index": parsed_skill_map.get(f_idx),
                    "domain_ids": domain_ids or [],
                }
            )

        if not file_groups:
            raise HTTPException(status_code=400, detail="Excel/CSVファイルが含まれていません。")

        if skill_saved_paths and not parsed_skill_map:
            parsed_skill_map = {i: 0 for i in range(len(file_groups))}
            for g in file_groups:
                g["skill_record_index"] = 0

        _cleanup_finished_mem_tasks()
        review_id = str(uuid.uuid4())

        # ---- 链式模式（兼容 V1 ReviewRecord 在线造 Skill → 自动开审） ----
        used_record_indices = sorted({i for i in parsed_skill_map.values() if 0 <= i < len(skill_saved_paths)})
        if skill_saved_paths and used_record_indices:
            bdir = batch_dir_for(review_number, review_skills_dir)
            multi_rec = len(used_record_indices) > 1
            rec_dirs = {
                ridx: (os.path.join(bdir, f"record_{ridx}") if multi_rec else bdir)
                for ridx in used_record_indices
            }
            used_paths = [skill_saved_paths[i] for i in used_record_indices]
            used_out_dirs = {pos: rec_dirs[ridx] for pos, ridx in enumerate(used_record_indices)}
            skill_task_id = _create_skill_task(
                [_record_display_name(p) for p in used_paths],
                review_number,
                chained_review_id=review_id,
            )
            _create_review_task(
                review_id,
                file_groups,
                uploaded_filenames,
                skills=[],
                thinking_enabled=thinking_enabled,
                schedule_mode=eff_schedule_mode,
                skill_review_number=review_number,
                status="waiting_skills",
                skill_task_id=skill_task_id,
                review_number=review_number,
                skill_record_dirs=rec_dirs,
            )
            _start_skill_generation_thread(skill_task_id, used_paths, used_out_dirs)
            return {
                "review_id": review_id,
                "skill_task_id": skill_task_id,
                "review_number": review_number,
                "skill_review_number": review_number,
                "chained": True,
                "total_steps": 0,
                "num_files": len(file_groups),
                "filenames": uploaded_filenames,
                "file_groups": [
                    {
                        "filename": g["filename"],
                        "num_chunks": g["num_chunks"],
                        "is_swi": g["is_swi"],
                        "log_filename": g["log_filename"],
                        "num_cases": g["parse_result"].raw_workbook_meta.get("num_cases"),
                    }
                    for g in file_groups
                ],
            }

        # ---- 常规模式（优先使用选定的持久化 Domain Skill，指定 skill_review_number 时加载旧批次） ----
        default_skills: List[DomainSkillPack] = []
        used_skill_num: Optional[str] = None
        if skill_review_number:
            bdir = batch_dir_for(skill_review_number, review_skills_dir)
            default_skills = load_legacy_skills(bdir)
            if not default_skills:
                raise HTTPException(
                    status_code=400,
                    detail=f"指定されたスキルセット（レビュー番号 {skill_review_number}）が見つかりません",
                )
            used_skill_num = skill_review_number
            for g in file_groups:
                g["skills"] = default_skills
        else:
            try:
                default_skills = skill_provider.load_domain_packs(skill_provider.match_domains_by_filename(""))
            except SkillPackNotFoundError:
                default_skills, used_skill_num = load_latest_legacy_skills(review_skills_dir)

        total_steps = _finalize_file_groups(file_groups, default_skills)
        init_status = "scheduled_night" if rc.should_pause(eff_schedule_mode) else "pending"
        _create_review_task(
            review_id,
            file_groups,
            uploaded_filenames,
            default_skills,
            thinking_enabled=thinking_enabled,
            schedule_mode=eff_schedule_mode,
            skill_review_number=used_skill_num,
            status=init_status,
            review_number=review_number,
        )

        _try_launch_review_worker(review_id, thread_prefix="review", force_immediate=False)

        first_skills = file_groups[0].get("skills") or default_skills
        return {
            "review_id": review_id,
            "total_steps": total_steps,
            "num_files": len(file_groups),
            "file_groups": [
                {
                    "filename": g["filename"],
                    "num_chunks": g["num_chunks"],
                    "total_steps": g["total_steps"],
                    "is_swi": g["is_swi"],
                    "log_filename": g["log_filename"],
                    "num_cases": g["parse_result"].raw_workbook_meta.get("num_cases"),
                    "domain_ids": g["domain_ids"],
                }
                for g in file_groups
            ],
            "num_chunks": file_groups[0]["num_chunks"],
            "num_skills": max(1, len(first_skills)),
            "parallel_workers": review_tasks[review_id]["parallel_workers"],
            "skill_names": [s.display_name for s in first_skills],
            "skill_review_number": used_skill_num,
            "review_number": review_number,
            "schedule_mode": eff_schedule_mode,
            "filenames": uploaded_filenames,
        }

    # [SWI一時無効化：現在モデルがログ解析未対応のため一時コメントアウト。将来再開時に解除]
    # @app.post("/api/swi-sheets")
    # async def list_swi_sheets(file: UploadFile = File(...)):
    #     if not file or not file.filename:
    #         raise HTTPException(status_code=400, detail="ファイルが指定されていません")
    #     ext = os.path.splitext(file.filename)[1].lower()
    #     if ext not in (".xlsx", ".xlsm"):
    #         raise HTTPException(status_code=400, detail="SWI成績書は.xlsx形式のみ対応しています")
    #     data = await file.read()
    #     try:
    #         sheets = list_swi_sheets_from_bytes(data)
    #     except Exception as exc:
    #         raise HTTPException(status_code=400, detail=f"シート一覧の取得に失敗しました: {exc}") from exc
    #     return {"filename": file.filename, "sheets": sheets}

    @app.get("/api/review-stream/{review_id}")
    async def review_stream(review_id: str):
        if review_id not in review_tasks:
            raise HTTPException(status_code=404, detail="レビューIDが見つかりません")
        task = review_tasks[review_id]
        task_queue: Queue = task["queue"]

        async def event_generator():
            while True:
                try:
                    msg = await asyncio.get_event_loop().run_in_executor(
                        None, lambda: task_queue.get(timeout=0.4)
                    )
                    yield f"data: {json.dumps(msg, ensure_ascii=False)}\n\n"
                    if msg.get("type") in ("complete", "error", "cancelled", "paused_window"):
                        break
                except Empty:
                    status = task.get("status", "unknown")
                    yield f"data: {json.dumps({'type': 'heartbeat', 'status': status}, ensure_ascii=False)}\n\n"
                    if status in ("completed", "error", "cancelled", "paused_window") and task.get("result"):
                        yield f"data: {json.dumps(task['result'], ensure_ascii=False)}\n\n"
                        break
                    await asyncio.sleep(0.1)

        return StreamingResponse(
            event_generator(),
            media_type="text/event-stream",
            headers={
                "Cache-Control": "no-cache",
                "Connection": "keep-alive",
                "X-Accel-Buffering": "no",
            },
        )

    # ================= 旧版在线 Skill 创建 API（完整向后兼容） =================

    def _create_skill_task(filenames: List[str], review_number: str, chained_review_id: Optional[str] = None) -> str:
        finished = [tid for tid, t in skill_tasks.items() if t.get("status") in ("completed", "error", "cancelled")]
        if len(finished) > MAX_FINISHED_SKILL_TASKS:
            finished.sort(key=lambda tid: skill_tasks[tid].get("created_at", ""))
            for tid in finished[: len(finished) - MAX_FINISHED_SKILL_TASKS]:
                skill_tasks.pop(tid, None)
        task_id = str(uuid.uuid4())
        skill_tasks[task_id] = {
            "events": [],
            "status": "pending",
            "result": None,
            "review_number": review_number,
            "chained_review_id": chained_review_id,
            "cancel_event": threading.Event(),
            "filenames": filenames,
            "created_at": now_cst().isoformat(),
        }
        return task_id

    def _notify_skill_event(task_id: str, evt: str, payload: Dict[str, Any]) -> None:
        t = skill_tasks.get(task_id)
        if t is None:
            return
        msg = dict(payload)
        msg["type"] = evt
        msg.setdefault("review_number", t.get("review_number"))
        t["events"].append(msg)

    def _finish_chained_review(review_id: str, cancelled: bool = False, error_message: Optional[str] = None) -> None:
        rt = review_tasks.get(review_id)
        if rt is None or rt.get("status") != "waiting_skills":
            return
        if cancelled:
            rt["status"] = "cancelled"
            res = {"type": "cancelled", "message": "skill生成がキャンセルされたため、レビューもキャンセルされました"}
        else:
            rt["status"] = "error"
            res = {"type": "error", "message": error_message or "skill生成に失敗したため、レビューを開始できませんでした"}
        rt["error_message"] = res["message"]
        rt["result"] = res
        checkpoint_store.update_task_status(review_id, rt["status"], error_message=res["message"])
        rt["queue"].put(res)

    def _start_chained_review(review_id: str) -> None:
        rt = review_tasks.get(review_id)
        if rt is None or rt.get("status") != "waiting_skills":
            return
        rec_dirs = rt.get("skill_record_dirs") or {}
        any_skills = False
        for g in rt["file_groups"]:
            ridx = g.get("skill_record_index")
            g_skills = load_legacy_skills(rec_dirs[ridx]) if ridx is not None and ridx in rec_dirs else []
            if not g_skills:
                g_skills, _ = load_latest_legacy_skills(review_skills_dir)
            g["skills"] = g_skills
            any_skills = any_skills or bool(g_skills)
        if not any_skills:
            _finish_chained_review(review_id, error_message="生成されたスキルセットのロードに失敗しました")
            return
        total_steps = _finalize_file_groups(rt["file_groups"], [])
        first_skills = rt["file_groups"][0]["skills"]
        rt["skill_names"] = [s.display_name for s in first_skills]
        rt["num_skills"] = len(first_skills)
        rt["total_steps"] = total_steps
        checkpoint_store.update_task_status(review_id, "running", total_steps=total_steps)
        _try_launch_review_worker(review_id, thread_prefix="review", force_immediate=False)

    def _run_skill_generation(task_id: str, file_paths: List[str], out_dirs: Optional[Dict[int, str]] = None) -> None:
        t = skill_tasks[task_id]
        rev_num = t["review_number"]
        chained_rid = t.get("chained_review_id")
        notify = lambda evt, payload: _notify_skill_event(task_id, evt, payload)
        try:
            if t["cancel_event"].is_set() or t["status"] == "cancelled":
                return
            t["status"] = "running"
            if out_dirs:
                result: Dict[str, Any] = {"review_number": rev_num, "categories": [], "skills": [], "errors": [], "records": []}
                for pos, fp in enumerate(file_paths):
                    if t["cancel_event"].is_set():
                        return
                    if len(file_paths) > 1:
                        notify("record_start", {"index": pos, "total": len(file_paths), "filename": _record_display_name(fp)})
                    rr = generate_skills_from_records(
                        client, [fp], progress_callback=notify, cancel_event=t["cancel_event"], review_number=rev_num, output_dir=out_dirs.get(pos)
                    )
                    result["categories"].extend(rr.get("categories", []))
                    result["skills"].extend(rr.get("skills", []))
                    result["errors"].extend(rr.get("errors", []))
                    result["records"].append({"index": pos, "filename": _record_display_name(fp), "skills": len(rr.get("skills", [])), "errors": rr.get("errors", [])})
                loaded = sum(verify_generated_skills(d)[0] for d in out_dirs.values() if d)
            else:
                bdir = batch_dir_for(rev_num, review_skills_dir)
                result = generate_skills_from_records(
                    client, file_paths, progress_callback=notify, cancel_event=t["cancel_event"], review_number=rev_num, output_dir=bdir
                )
                loaded, _ = verify_generated_skills(bdir)
            if t["cancel_event"].is_set() or t["status"] == "cancelled":
                return
            result["loaded_skills"] = loaded
            t["status"] = "completed"
            t["result"] = {"type": "complete", **result}
            notify("complete", result)
            if chained_rid:
                _start_chained_review(chained_rid)
        except Exception as exc:
            if t["cancel_event"].is_set() or t["status"] == "cancelled":
                return
            logger.error("skill生成异常: %s", exc)
            t["status"] = "error"
            t["result"] = {"type": "error", "message": "skill生成中にエラーが発生しました"}
            notify("error", {"message": t["result"]["message"]})
            if chained_rid:
                _finish_chained_review(chained_rid)

    def _start_skill_generation_thread(task_id: str, file_paths: List[str], out_dirs: Optional[Dict[int, str]] = None) -> None:
        threading.Thread(
            target=_run_skill_generation,
            args=(task_id, file_paths, out_dirs),
            name=f"skill-gen-{task_id[:8]}",
            daemon=True,
        ).start()

    @app.post("/api/skills/generate")
    async def generate_skills_endpoint(files: List[UploadFile] = File(...)):
        if not files:
            raise HTTPException(status_code=400, detail="ReviewRecordファイルを指定してください")
        rev_num = generate_review_number()
        skill_src_dir = os.path.join(upload_dir, rev_num, "skills_src")
        os.makedirs(skill_src_dir, exist_ok=True)
        saved_paths, fnames = [], []
        for f in files:
            if not f or not f.filename:
                continue
            safe_name = _safe_filename(f.filename, ".xlsx")
            if os.path.splitext(safe_name)[1].lower() not in (".xlsx", ".xlsm"):
                raise HTTPException(status_code=400, detail=f"ReviewRecordは.xlsx形式のみサポートされています: {safe_name}")
            sp = os.path.join(skill_src_dir, f"rec{len(saved_paths)}_{safe_name}")
            with open(sp, "wb") as fh:
                fh.write(await f.read())
            saved_paths.append(sp)
            fnames.append(safe_name)
        tid = _create_skill_task(fnames, rev_num)
        _start_skill_generation_thread(tid, saved_paths)
        return {"task_id": tid, "review_number": rev_num, "filenames": fnames}

    @app.get("/api/skills/generate-stream/{task_id}")
    async def skill_generate_stream(task_id: str, after: int = 0):
        if task_id not in skill_tasks:
            raise HTTPException(status_code=404, detail="skill生成タスクが見つかりません")
        t = skill_tasks[task_id]

        async def gen():
            idx = max(0, after)
            while True:
                events = t["events"]
                if idx < len(events):
                    msg = events[idx]
                    idx += 1
                    yield f"data: {json.dumps(msg, ensure_ascii=False)}\n\n"
                    if msg.get("type") in ("complete", "error", "cancelled"):
                        return
                    continue
                status = t.get("status", "unknown")
                yield f"data: {json.dumps({'type': 'heartbeat', 'status': status}, ensure_ascii=False)}\n\n"
                if status in ("completed", "error", "cancelled") and t.get("result"):
                    yield f"data: {json.dumps(t['result'], ensure_ascii=False)}\n\n"
                    return
                await asyncio.sleep(0.25)

        return StreamingResponse(gen(), media_type="text/event-stream", headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})

    @app.get("/api/skills/tasks")
    async def list_skill_tasks():
        out = []
        for tid, t in skill_tasks.items():
            r = t.get("result")
            summary = (
                {
                    "type": r.get("type"),
                    "skills_count": len(r.get("skills", []) or []),
                    "loaded_skills": r.get("loaded_skills", 0),
                    "errors_count": len(r.get("errors", []) or []),
                    "message": r.get("message"),
                }
                if r
                else None
            )
            out.append(
                {
                    "task_id": tid,
                    "status": t.get("status"),
                    "review_number": t.get("review_number"),
                    "filenames": t.get("filenames", []),
                    "chained_review_id": t.get("chained_review_id"),
                    "created_at": t.get("created_at"),
                    "result": summary,
                }
            )
        return out

    @app.get("/api/skills/tasks/{task_id}")
    async def get_skill_task(task_id: str):
        if task_id not in skill_tasks:
            raise HTTPException(status_code=404, detail="skill生成タスクが見つかりません")
        t = skill_tasks[task_id]
        return {
            "task_id": task_id,
            "status": t.get("status"),
            "review_number": t.get("review_number"),
            "filenames": t.get("filenames", []),
            "chained_review_id": t.get("chained_review_id"),
            "result": t.get("result"),
        }

    @app.post("/api/skills/generate/{task_id}/cancel")
    async def cancel_skill_task(task_id: str):
        if task_id not in skill_tasks:
            raise HTTPException(status_code=404, detail="skill生成タスクが見つかりません")
        t = skill_tasks[task_id]
        if t.get("status") in ("completed", "error", "cancelled"):
            raise HTTPException(status_code=400, detail="このskill生成は既に終了しています")
        t["cancel_event"].set()
        t["status"] = "cancelled"
        t["result"] = {"type": "cancelled", "message": "skill生成はキャンセルされました"}
        _notify_skill_event(task_id, "cancelled", {"message": t["result"]["message"]})
        if t.get("chained_review_id"):
            _finish_chained_review(t["chained_review_id"], cancelled=True)
        return {"message": "skill生成をキャンセルしました", "task_id": task_id, "status": "cancelled"}

    # ================= Review 任务管理与断点恢复路由 =================

    @app.get("/api/review-tasks")
    async def list_review_tasks():
        out = []
        for rid, t in review_tasks.items():
            out.append(
                {
                    "id": rid,
                    "status": t.get("status", "unknown"),
                    "schedule_mode": t.get("schedule_mode", "immediate"),
                    "filenames": t.get("filenames", []),
                    "created_at": t.get("created_at"),
                    "total_steps": t.get("total_steps", 0),
                    "completed_steps": t.get("completed_steps", 0),
                    "num_files": t.get("num_files", 1),
                    "current_file_index": t.get("current_file_index", 0),
                    "completed_files": len([r for r in t.get("file_results", []) if r.get("session_id")]),
                    "points_count": len(t.get("points", [])),
                    "chunk_errors": t.get("chunk_errors", 0),
                    "error_message": t.get("error_message"),
                    "has_swi_files": t.get("has_swi_files", False),
                    "log_filenames": t.get("log_filenames", []),
                    "skill_review_number": t.get("skill_review_number"),
                    "review_number": t.get("review_number"),
                    "skill_task_id": t.get("skill_task_id"),
                }
            )
        return out

    @app.get("/api/review-tasks/{review_id}")
    async def get_review_task(review_id: str):
        if review_id not in review_tasks:
            raise HTTPException(status_code=404, detail="レビューIDが見つかりません")
        t = review_tasks[review_id]
        return {
            "id": review_id,
            "status": t.get("status", "unknown"),
            "schedule_mode": t.get("schedule_mode", "immediate"),
            "filenames": t.get("filenames", []),
            "created_at": t.get("created_at"),
            "total_steps": t.get("total_steps", 0),
            "num_files": t.get("num_files", 1),
            "current_file_index": t.get("current_file_index", 0),
            "num_chunks": t.get("num_chunks", 0),
            "file_total_steps": t.get("file_total_steps", 0),
            "file_completed_steps": t.get("file_completed_steps", 0),
            "num_skills": t.get("num_skills", 0),
            "skill_names": t.get("skill_names", []),
            "current_file_skill_names": t.get("current_file_skill_names", []),
            "parallel_workers": t.get("parallel_workers", 1),
            "is_swi": t.get("current_file_is_swi", False),
            "completed_steps": t.get("completed_steps", 0),
            "skills_progress": t.get("skills_progress", []),
            "points": t.get("points", []),
            "chunk_errors": t.get("chunk_errors", 0),
            "file_results": t.get("file_results", []),
            "session_id": t.get("session_id"),
            "record_excel_filename": t.get("record_excel_filename"),
            "error_message": t.get("error_message"),
            "has_swi_files": t.get("has_swi_files", False),
            "log_filenames": t.get("log_filenames", []),
            "skill_review_number": t.get("skill_review_number"),
            "review_number": t.get("review_number"),
            "skill_task_id": t.get("skill_task_id"),
        }

    @app.post("/api/review-tasks/{review_id}/resume")
    async def resume_review_task(review_id: str):
        if review_id not in review_tasks:
            raise HTTPException(status_code=404, detail="レビューIDが見つかりません")
        t = review_tasks[review_id]
        if t.get("status") not in ("paused_window", "scheduled_night"):
            raise HTTPException(status_code=400, detail=f"現在の状態（{t.get('status')}）からは再開できません")
        if not _try_launch_review_worker(review_id, thread_prefix="resume", force_immediate=True):
            raise HTTPException(status_code=409, detail="このレビューは既に再開処理中です")
        return {
            "review_id": review_id,
            "status": "running",
            "message": "中断箇所からレビューを再開しました",
        }

    @app.post("/api/review-tasks/{review_id}/cancel")
    async def cancel_review_task(review_id: str):
        if review_id not in review_tasks:
            raise HTTPException(status_code=404, detail="レビューIDが見つかりません")
        t = review_tasks[review_id]
        status = t.get("status")
        if status in ("completed", "error", "cancelled"):
            raise HTTPException(status_code=400, detail=f"このレビューは既に終了しています（状態: {status}）")
        t["cancel_event"].set()
        t["status"] = "cancelled"
        checkpoint_store.update_task_status(review_id, "cancelled")
        if status == "waiting_skills" and t.get("skill_task_id") in skill_tasks:
            st = skill_tasks[t["skill_task_id"]]
            st["cancel_event"].set()
            st["status"] = "cancelled"
        res = {"type": "cancelled", "message": "レビューはキャンセルされました"}
        t["result"] = res
        t["queue"].put(res)
        return {"message": "レビューをキャンセルしました", "review_id": review_id, "status": "cancelled"}

    # ================= 旧版同步接口兼容 =================

    @app.post("/api/upload-and-review", response_model=ReviewResponse)
    async def upload_and_review(files: List[UploadFile] = File(...), thinking_enabled: bool = Form(True)):
        if not files:
            raise HTTPException(status_code=400, detail="ファイルが選択されていません")
        rev_num = generate_review_number()
        sync_batch_dir = os.path.join(upload_dir, rev_num)
        os.makedirs(sync_batch_dir, exist_ok=True)
        all_points: List[PointOutItem] = []
        fnames: List[str] = []
        for idx, f in enumerate(files):
            if not f or not f.filename:
                continue
            safe_name = _safe_filename(f.filename)
            ext = os.path.splitext(safe_name)[1].lower()
            if ext not in ALLOWED_EXTENSIONS:
                raise HTTPException(status_code=400, detail=f"サポートされていないファイル形式: {ext}")
            slot_dir = os.path.join(sync_batch_dir, f"f{idx}") if len(files) > 1 else sync_batch_dir
            os.makedirs(slot_dir, exist_ok=True)
            sp = os.path.join(slot_dir, safe_name)
            with open(sp, "wb") as fh:
                fh.write(await f.read())
            rid = str(uuid.uuid4())
            checkpoint_store.upsert_task(rid, rev_num, "running", "immediate", thinking_enabled, {"filenames": [safe_name]})
            try:
                parser = registry.resolve_parser(safe_name, sp)
                pres = parser.parse(sp, safe_name, chunk_max_chars=profile.chunk_max_chars)
                skills = skill_provider.load_domain_packs(skill_provider.match_domains_by_filename(safe_name))
                pipe = registry.get_pipeline(parser.stage)
                ctx = PipelineExecutionContext(
                    review_id=rid,
                    file_index=0,
                    filename=safe_name,
                    thinking_enabled=thinking_enabled,
                    schedule_mode="immediate",
                    cancel_event=threading.Event(),
                    pause_requested_fn=lambda: False,
                )
                pts = pipe.execute(pres, skills, ctx)
            except AIReviewBaseError as exc:
                checkpoint_store.update_task_status(rid, "error", error_message=exc.message)
                raise HTTPException(status_code=exc.http_status, detail=exc.message) from exc
            checkpoint_store.update_task_status(rid, "completed")
            all_points.extend(pts)
            fnames.append(safe_name)

        if not fnames:
            raise HTTPException(status_code=400, detail="有効なファイルが含まれていません")

        art = registry.get_exporter().export(all_points, fnames[0], now_cst(), sync_batch_dir, generate_chinese=False)
        rel_jp = _rel_upload_key(art.jp_excel_path, upload_dir)
        sid = str(uuid.uuid4())
        feedback_store.save_session(
            ReviewSession(
                id=sid,
                files=fnames,
                points=all_points,
                record_excel_filename=rel_jp,
                review_number=rev_num,
            )
        )
        return ReviewResponse(
            session_id=sid,
            points=all_points,
            total_count=len(all_points),
            message=f"{len(fnames)} ファイルのレビューが完了しました。{len(all_points)} 件の指摘が生成されました。",
            record_excel_path=art.jp_excel_path,
            record_excel_filename=rel_jp,
        )

    # ================= 会话历史、人工反馈与 DB 一键导出路由 =================

    @app.get("/api/sessions")
    async def get_all_sessions():
        sessions = feedback_store.get_all_sessions()
        out = []
        for _, session in sessions.items():
            counts = {"未対応": 0, "対応完了": 0, "修正不要": 0, "誤指摘": 0}
            for pt in session.points:
                counts[pt.status.value] = counts.get(pt.status.value, 0) + 1
            out.append(
                {
                    "id": session.id,
                    "created_at": session.created_at,
                    "files": session.files,
                    "total_points": len(session.points),
                    "status_counts": counts,
                    "skill_review_number": session.skill_review_number,
                    "review_number": session.review_number,
                    "domain_ids": session.domain_ids,
                }
            )
        return out

    @app.get("/api/sessions/{session_id}")
    async def get_session(session_id: str):
        session = feedback_store.get_session(session_id)
        if not session:
            raise HTTPException(status_code=404, detail="セッションが見つかりません")
        return session

    @app.put("/api/sessions/{session_id}/points/{point_id}/status")
    async def update_point_status(session_id: str, point_id: str, request: UpdateStatusRequest):
        point = feedback_store.update_point_status(
            session_id,
            point_id,
            request.status,
            reject_reason=request.reject_reason,
        )
        if not point:
            raise HTTPException(status_code=404, detail="指摘またはセッションが見つかりません")
        return {"message": f"指摘の状態を「{request.status.value}」に更新しました", "point": point}

    @app.put("/api/sessions/{session_id}/points/bulk-status")
    async def bulk_update_status(session_id: str, updates: List[UpdateStatusRequest]):
        results = []
        for upd in updates:
            pt = feedback_store.update_point_status(
                session_id, upd.point_id, upd.status, reject_reason=upd.reject_reason
            )
            if pt:
                results.append({"point_id": upd.point_id, "new_status": upd.status.value})
        return {"updated": len(results), "results": results}

    @app.delete("/api/sessions/{session_id}")
    async def delete_session(session_id: str):
        if not feedback_store.delete_session(session_id):
            raise HTTPException(status_code=404, detail="セッションが見つかりません")
        return {"message": "セッションを削除しました"}

    @app.get("/api/download-record/{filename:path}")
    async def download_record_excel(filename: str):
        norm_rel = (filename or "").replace("\\", "/").strip().lstrip("/")
        parts = [p for p in norm_rel.split("/") if p]
        if not parts or any(p in (".", "..") for p in parts):
            raise HTTPException(status_code=400, detail="不正なファイルパスです")
        abs_upload_root = os.path.abspath(upload_dir)
        fpath = os.path.abspath(os.path.join(abs_upload_root, *parts))
        try:
            within = os.path.commonpath([fpath, abs_upload_root]) == abs_upload_root
        except ValueError:
            within = False
        if not within or fpath == abs_upload_root:
            raise HTTPException(status_code=400, detail="不正なファイルパスです")
        if not os.path.isfile(fpath):
            raise HTTPException(status_code=404, detail="AIReviewRecordファイルが見つかりません")
        return FileResponse(
            path=fpath,
            filename=os.path.basename(fpath),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    @app.get("/api/export-db-xlsx")
    async def export_database_xlsx():
        """前端一键导出 SQLite 全库（会话、指摘反馈含誤指摘理由、SVN对齐样本）为纯文本 .xlsx。"""
        db_export_dir = os.path.join(upload_dir, "_db_exports")
        os.makedirs(db_export_dir, exist_ok=True)
        out_path = feedback_store.export_database_to_xlsx(output_dir=db_export_dir)
        return FileResponse(
            path=out_path,
            filename=os.path.basename(out_path),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return app


app = create_app()


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=SERVER_PORT)
