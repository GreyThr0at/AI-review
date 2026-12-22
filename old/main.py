# FastAPI 主应用入口

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FastAPI主应用：AI Excel/CSVレビューシステム
逻辑：上传Excel/CSV文件，读取内容后AI指出文件中的问题

SSE进度推送：
1. POST /api/upload - 上传文件，返回review_id和总步骤数
2. GET /api/review-stream/{review_id} - SSE流式推送进度和最终结果
3. 保留 POST /api/upload-and-review - 旧版同步接口（向后兼容）
"""

import os
import uuid
import json
import logging
import asyncio
import threading
from typing import List, Dict, Callable
from queue import Queue, Empty

from fastapi import FastAPI, UploadFile, File, HTTPException, Form, Request
from fastapi.responses import HTMLResponse, FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware

from config import UPLOAD_DIR, ALLOWED_EXTENSIONS, SKILL_DIR, MAX_PARALLEL_LLM_CALLS, now_cst
from models import (
    ReviewSession, PointOutItem, ReviewStatus,
    UpdateStatusRequest, ReviewResponse
)
from llm_service import LLMService
from storage_service import StorageService
from excel_reader_service import read_excel_content, read_excel_chunks, ExcelChunk
from skill_loader_service import load_skills, load_latest_skills
from review_record_service import generate_review_record, generate_review_record_chinese
from swi_reader_service import (
    read_swi_test_cases, build_swi_chunks, is_swi_file, SWILogFinder,
    list_swi_sheets_from_bytes,
)
from cleanup_service import start_cleanup_scheduler
from skill_maker_service import (
    generate_skills_from_records, verify_generated_skills,
    generate_review_number, batch_dir_for,
)

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# 创建FastAPI应用
app = FastAPI(
    title="AI 帳票レビューシステム",
    description="帳票ファイルのAI指摘生成・管理システム",
    version="1.0.0"
)

# CORS中间件
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# 确保上传目录存在
os.makedirs(UPLOAD_DIR, exist_ok=True)

# 初始化服务
llm_service = LLMService()
storage_service = StorageService()

# 加载review skills（最新のスキルセットバッチ）
# スキルセットはレビュー番号ごとのバッチディレクトリ（SKILL_DIR/R...）で管理され、
# 指定が無いレビューは最新バッチのスキルで実行される
review_skills, latest_skill_number = load_latest_skills(SKILL_DIR)
logger.info(f"加载了 {len(review_skills)} 个review skills（スキルセット: {latest_skill_number}）")
for skill in review_skills:
    logger.info(f"  - {skill.name}: cause_category={skill.cause_category}")

# 静态文件服务（前端）
# ブラウザが古いJS/CSSをキャッシュし続けないよう、常に再検証させる（変更時のみ再取得）
frontend_dir = os.path.join(os.path.dirname(os.path.dirname(__file__)), "frontend")
if os.path.exists(frontend_dir):
    @app.middleware("http")
    async def static_no_cache(request: Request, call_next):
        response = await call_next(request)
        if request.url.path.startswith("/static/"):
            response.headers["Cache-Control"] = "no-cache"
        return response
    app.mount("/static", StaticFiles(directory=frontend_dir), name="static")

# ================= SSE进度推送状态管理 =================
# 存储每个review任务的进度队列和结果
# 任务在后台线程中执行，页面关闭后任务仍继续运行（履历可见「レビュー中」状態）
review_tasks: Dict[str, Dict] = {}  # {review_id: {queue, chunks, filenames, status, result, ...}}

# 自動クリーンアップ（保存期間30日超過のアップロード文書・レビュー記録・ログ等を定期的に削除）
start_cleanup_scheduler(storage_service, review_tasks)

# 已完结（completed/error/cancelled）任务的最大保留数（内存清理用）
MAX_FINISHED_TASKS = 20


def _cleanup_finished_tasks():
    """清理旧的已完结任务，防止review_tasks无限增长（运行中任务不会被清理）"""
    finished_ids = [
        rid for rid, t in review_tasks.items()
        if t.get("status") in ("completed", "error", "cancelled")
    ]
    if len(finished_ids) <= MAX_FINISHED_TASKS:
        return
    # 按创建时间升序排列，删除最旧的
    finished_ids.sort(key=lambda rid: review_tasks[rid].get("created_at", ""))
    remove_count = len(finished_ids) - MAX_FINISHED_TASKS
    for rid in finished_ids[:remove_count]:
        review_tasks.pop(rid, None)
        logger.info(f"已清理旧的完结review任务: {rid}")


# ================= Review任务执行共通函数 =================
# 通常アップロード（/api/upload）と スキル作成→レビューのチェーンフローの
# 両方から同じ実行関数を使う（レビューにはタスクごとのスキルセットを用いる）

def _finalize_file_groups(file_groups: List[Dict], skills) -> int:
    """使用するスキルセット確定後に各ファイルの総ステップ数を確定させる
    （非SWIファイルは スキル数×チャンク数。SWIファイルはケース数で既に確定済み）
    ファイルごとにスキルセットが異なる場合（ReviewRecord 1対1対応）は
    グループ固有の skills を優先する"""
    for g in file_groups:
        group_skills = g.get("skills") if g.get("skills") is not None else skills
        n = len(group_skills) if group_skills else 1
        if not g.get("is_swi"):
            g["total_steps"] = n * g["num_chunks"]
    return sum(g["total_steps"] for g in file_groups)


def _create_review_task(review_id: str, file_groups: List[Dict], uploaded_filenames: List[str],
                        skills, thinking_enabled: bool, skill_review_number: str = None,
                        status: str = "pending", skill_task_id: str = None,
                        review_number: str = None, skill_record_dirs: Dict[int, str] = None):
    """reviewタスクの状態エントリを作成する（実行スレッドは別途起動）"""
    total_steps = sum(g["total_steps"] for g in file_groups)
    parallel_workers = max(1, min(MAX_PARALLEL_LLM_CALLS, max(g["total_steps"] for g in file_groups)))
    num_skills = len(skills) if skills else 1
    skill_names = [s.cause_category for s in skills]
    review_tasks[review_id] = {
        "queue": Queue(),
        "file_groups": file_groups,
        "filenames": uploaded_filenames,
        "status": status,  # pending -> running -> completed/error/cancelled
        "result": None,
        "created_at": now_cst().isoformat(),
        # 全体進捗（履歴表示・再接続用）
        "total_steps": total_steps,
        "num_files": len(file_groups),
        "current_file_index": 0,
        "num_chunks": file_groups[0]["num_chunks"],        # 現在レビュー中ファイルのchunk数（milestone再初期化用）
        "file_total_steps": file_groups[0]["total_steps"],  # 現在ファイルのステップ数
        "file_completed_steps": 0,                          # 現在ファイルの完了ステップ数
        "num_skills": num_skills,
        "skill_names": skill_names,
        "parallel_workers": parallel_workers,
        "completed_steps": 0,     # 全体完了ステップ数
        "skills_progress": [],   # 現在ファイルのスキル進捗スナップショット
        "points": [],            # 流式累积的指摘（全ファイル分。dict形式、file_name付き）
        "chunk_errors": 0,       # chunk错误数
        "file_results": [],      # ファイル別結果 [{file_index, filename, session_id, record_excel_filename, points_count, error_message}]
        "session_id": None,      # 単一ファイル時のみ（互換用）
        "record_excel_filename": None,
        "error_message": None,
        "cancel_event": threading.Event(),
        # SWIレビュー情報（履歴表示用）
        "has_swi_files": any(g.get("is_swi") for g in file_groups),
        "current_file_is_swi": file_groups[0].get("is_swi", False),  # 現在ファイルがSWIか（再接続用）
        "log_filenames": [g.get("log_filename") for g in file_groups if g.get("log_filename")],
        # ---- このレビューで使用するスキルセット（バッチ＝レビュー番号で固定） ----
        "skills": skills,
        "skill_review_number": skill_review_number,
        "skill_task_id": skill_task_id,
        "review_number": review_number,   # このレビュー固有の番号（履歴識別用）
        # ReviewRecord（スキルセット）ごとの出力ディレクトリ {record_index: dir}
        "skill_record_dirs": skill_record_dirs or {},
        "thinking_enabled": thinking_enabled,
    }


def _execute_review(review_id: str):
    """review本体を実行する（バックグラウンドスレッドで実行。
    通常アップロードと スキル作成完了後のチェーンレビューの両方から呼ばれる）"""
    task = review_tasks[review_id]
    task_queue = task["queue"]
    cancel_event = task["cancel_event"]
    file_groups = task["file_groups"]
    skills = task["skills"]              # タスク固有のスキルセット（作成直行の新スキル含む）
    total_steps = task["total_steps"]
    thinking_enabled = task["thinking_enabled"]
    uploaded_filenames = task["filenames"]

    try:
        if task["status"] in ("pending", "waiting_skills"):
            task["status"] = "running"

        # レビュー開始メタデータ（フロントの進捗表示初期化用。
        # チェーン/再接続時はアップロード応答にスキル情報が無いため必須）
        first_skills = file_groups[0].get("skills") if file_groups[0].get("skills") is not None else skills
        task_queue.put({
            "type": "review_start",
            "skill_names": [s.cause_category for s in (first_skills or [])],
            "num_chunks": file_groups[0]["num_chunks"],
            "parallel_workers": task["parallel_workers"],
            "is_swi": file_groups[0].get("is_swi", False),
            "total_steps": total_steps,
            "num_files": len(file_groups),
            "filenames": uploaded_filenames,
            "skill_review_number": task.get("skill_review_number"),
            "review_number": task.get("review_number"),
        })

        overall_completed = 0
        num_files = len(file_groups)

        for file_index, group in enumerate(file_groups):
            # ファイル開始前にキャンセルチェック
            if cancel_event.is_set():
                break

            filename = group["filename"]
            file_chunks = group["chunks"]
            file_total = group["total_steps"]
            offset = overall_completed
            # このファイル専用のスキルセット（ReviewRecord 1対1対応時）を優先
            file_skills = group.get("skills") if group.get("skills") is not None else skills

            # 現在ファイル情報をタスク状態に反映（履歴・再接続用）
            task["current_file_index"] = file_index
            task["num_chunks"] = group["num_chunks"]
            task["file_total_steps"] = file_total
            task["file_completed_steps"] = 0
            task["current_file_is_swi"] = group.get("is_swi", False)
            task["current_file_skill_names"] = [s.cause_category for s in (file_skills or [])]

            task_queue.put({
                "type": "file_start",
                "file_index": file_index,
                "file_total": num_files,
                "file_name": filename,
                "file_chunks": group["num_chunks"],
                "overall_step": offset,
                "overall_total": total_steps,
                "is_swi": group.get("is_swi", False),
                "log_filename": group.get("log_filename"),
                "num_cases": group.get("num_cases"),
                "skill_names": [s.cause_category for s in (file_skills or [])],
            })

            # 定义进度回调函数（ファイル内のstepに全体オフセットを加算して報告）
            # ※ ループ変数を捕捉するためデフォルト引数で束縛する
            def progress_callback(step: int, total: int, skill_name: str, chunk_label: str, points_count: int, skills_progress: list = None, _offset=offset, _fi=file_index, _fn=filename, _ft=num_files):
                task["completed_steps"] = _offset + step
                task["file_completed_steps"] = step
                task["skills_progress"] = skills_progress or []
                task_queue.put({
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
                    "skills_progress": skills_progress or []
                })

            # 定义指摘流式回调函数：每完成一个chunk就推送该chunk的指摘到前端（ファイル名付き）
            def points_callback(points: list, skill_name: str, chunk_label: str, _fi=file_index, _fn=filename):
                point_dicts = [p.dict() for p in points]
                for pd in point_dicts:
                    pd["file_name"] = _fn
                # 累积到任务状态（履历から部分出力を参照可能にする）
                task["points"].extend(point_dicts)
                task_queue.put({
                    "type": "points",
                    "points": point_dicts,
                    "skill_name": skill_name,
                    "chunk_label": chunk_label,
                    "file_index": _fi,
                    "file_name": _fn,
                    "points_count": len(points)
                })

            # 定义错误回调函数：某个chunk review失败时通知前端（不作为PointOutItem返回）
            def error_callback(skill_name: str, chunk_label: str, error_message: str, retry_exhausted: bool, _fn=filename):
                task["chunk_errors"] = task.get("chunk_errors", 0) + 1
                task_queue.put({
                    "type": "chunk_error",
                    "skill_name": skill_name,
                    "chunk_label": chunk_label,
                    "file_name": _fn,
                    "error_message": error_message,
                    "retry_exhausted": retry_exhausted
                })

            # SWI自動指摘（ログ未アップロード検出等）をレビュー開始時に即時推送
            auto_points = group.get("auto_points") or []
            if auto_points:
                points_callback(auto_points, "SWI自動検出", "ログ未検出")

            # 1ファイル分のレビューを実行（このファイル専用のスキルセットで）
            file_error_message = None
            try:
                if file_skills:
                    if group.get("is_swi", False):
                        # SWIモード: 1ケース=1LLM呼び出し（全スキル統合）でケース並列レビュー
                        file_points = llm_service.generate_review_by_cases(
                            file_chunks, file_skills, progress_callback=progress_callback,
                            thinking_enabled=thinking_enabled,
                            points_callback=points_callback,
                            error_callback=error_callback,
                            cancel_event=cancel_event
                        )
                    else:
                        # 従来モード: (スキル×チャンク)タスク並列レビュー
                        file_points = llm_service.generate_review_by_chunks(
                            file_chunks, file_skills, progress_callback=progress_callback,
                            thinking_enabled=thinking_enabled,
                            points_callback=points_callback,
                            error_callback=error_callback,
                            cancel_event=cancel_event
                        )
                else:
                    file_points = llm_service.generate_review_generic_chunks(file_chunks)
                    # 通用review也通过points_callback推送
                    if file_points:
                        points_callback(file_points, "その他", "全体")
            except Exception as e:
                # ファイル単位のエラー：結果に記録して次のファイルへ継続
                logger.error(f"文件 {filename} review失败: {str(e)}")
                file_points = []
                file_error_message = str(e)

            # SWI自動指摘をファイルの指摘に含める（session・AIReviewRecordに記録される）
            if auto_points and file_error_message is None:
                file_points = list(auto_points) + list(file_points)

            # キャンセルされた場合：このファイルは保存せず終了
            if cancel_event.is_set():
                break

            if file_error_message is not None:
                # ファイルエラー：session保存せず次へ
                file_result = {
                    "file_index": file_index,
                    "filename": filename,
                    "session_id": None,
                    "record_excel_filename": None,
                    "points_count": 0,
                    "error_message": file_error_message
                }
                task["file_results"].append(file_result)
                task_queue.put({
                    "type": "file_error",
                    "file_index": file_index,
                    "file_total": num_files,
                    "file_name": filename,
                    "error_message": file_error_message,
                    "message": f"ファイル {filename} のレビューに失敗しました: {file_error_message}"
                })
                overall_completed += file_total
                task["completed_steps"] = overall_completed
                continue

            # 生成AIReviewRecord（1ファイル=1Excel、ファイル名をsourceに）
            record_excel_filename = None
            record_excel_filename_cn = None
            try:
                record_excel_path = generate_review_record(
                    points=file_points,
                    source_filename=filename,
                    review_date=now_cst(),
                    output_dir=UPLOAD_DIR
                )
                record_excel_filename = os.path.basename(record_excel_path)
                logger.info(f"AIReviewRecord Excel生成成功: {record_excel_filename}")
            except Exception as e:
                logger.error(f"AIReviewRecord Excel生成失败（{filename}）: {str(e)}")

            # 中国語版（RecordListの指摘本文のみ中国語）も同時に生成する
            if record_excel_filename:
                try:
                    cn_path = generate_review_record_chinese(
                        llm_service,
                        points=file_points,
                        source_filename=filename,
                        review_date=now_cst(),
                        output_dir=UPLOAD_DIR
                    )
                    if cn_path:
                        record_excel_filename_cn = os.path.basename(cn_path)
                        logger.info(f"AIReviewRecord 中国語版生成成功: {record_excel_filename_cn}")
                except Exception as e:
                    logger.error(f"AIReviewRecord 中国語版生成失败（{filename}）: {str(e)}")

            # 创建session（1ファイル=1セッション、使用スキルセットのレビュー番号を記録）
            session_id = str(uuid.uuid4())
            session = ReviewSession(
                id=session_id,
                files=[filename],
                points=file_points,
                record_excel_filename=record_excel_filename,
                record_excel_filename_cn=record_excel_filename_cn,
                skill_review_number=task.get("skill_review_number"),
                review_number=task.get("review_number"),
            )
            storage_service.save_session(session)

            file_result = {
                "file_index": file_index,
                "filename": filename,
                "session_id": session_id,
                "record_excel_filename": record_excel_filename,
                "record_excel_filename_cn": record_excel_filename_cn,
                "points_count": len(file_points),
                "error_message": None
            }
            task["file_results"].append(file_result)

            task_queue.put({
                "type": "file_complete",
                "file_index": file_index,
                "file_total": num_files,
                "file_name": filename,
                "session_id": session_id,
                "record_excel_filename": record_excel_filename,
                "record_excel_filename_cn": record_excel_filename_cn,
                "points_count": len(file_points),
                "message": f"ファイル {filename} のレビューが完了しました（{len(file_points)} 件の指摘）"
            })

            overall_completed += file_total
            task["completed_steps"] = overall_completed

        # ---- 全ファイル処理終了 ----

        # キャンセルされた場合：以降のファイルは保存されず終了
        if cancel_event.is_set():
            task["status"] = "cancelled"
            completed_files = len([r for r in task["file_results"] if r.get("session_id")])
            cancel_result = {
                "type": "cancelled",
                "message": f"レビューはキャンセルされました（{completed_files}/{num_files} ファイル完了）"
            }
            task["result"] = cancel_result
            task_queue.put(cancel_result)
            logger.info(f"Review任务被取消: {review_id}（{completed_files}/{num_files} ファイル完了、指摘 {len(task['points'])} 件）")
            return

        # 完了結果（単一ファイルは従来形式と互換、複数ファイルはファイル別結果を含む）
        successful = [r for r in task["file_results"] if r.get("session_id")]
        total_points_count = len(task["points"])
        chunk_errors = task.get("chunk_errors", 0)

        files_summary = [
            {
                "file_index": r["file_index"],
                "filename": r["filename"],
                "session_id": r["session_id"],
                "record_excel_filename": r["record_excel_filename"],
                "record_excel_filename_cn": r.get("record_excel_filename_cn"),
                "points_count": r["points_count"],
                "error_message": r["error_message"],
            }
            for r in task["file_results"]
        ]

        # 単一ファイル時は従来の単一ダウンロードボタンが使えるようにExcel名を設定
        record_excel_for_button = None
        record_excel_for_button_cn = None
        if num_files == 1 and successful:
            record_excel_for_button = successful[0]["record_excel_filename"]
            record_excel_for_button_cn = successful[0].get("record_excel_filename_cn")
        # 最終セッションID（単一ファイル時の互換用）
        last_session_id = successful[-1]["session_id"] if successful else None

        message = f"{num_files} ファイルのレビューが完了しました。合計 {total_points_count} 件の指摘が生成されました。"

        result = {
            "type": "complete",
            "session_id": last_session_id,
            "total_count": total_points_count,
            "message": message,
            "record_excel_filename": record_excel_for_button,
            "record_excel_filename_cn": record_excel_for_button_cn,
            "files": files_summary,
            "chunk_errors": chunk_errors,
            "skill_review_number": task.get("skill_review_number"),
            "review_number": task.get("review_number"),
        }

        task["status"] = "completed"
        task["result"] = result
        task["session_id"] = last_session_id
        task["record_excel_filename"] = record_excel_for_button
        task["record_excel_filename_cn"] = record_excel_for_button_cn
        task_queue.put(result)

    except Exception as e:
        logger.error(f"Review任务失败: {str(e)}")
        error_result = {
            "type": "error",
            "message": f"レビュー中にエラーが発生しました: {str(e)}"
        }
        task["status"] = "error"
        task["result"] = error_result
        task["error_message"] = str(e)
        task_queue.put(error_result)


# ================= 页面路由 =================

@app.get("/", response_class=HTMLResponse)
async def index():
    """主页"""
    html_path = os.path.join(frontend_dir, "index.html")
    if os.path.exists(html_path):
        with open(html_path, 'r', encoding='utf-8') as f:
            return f.read()
    return HTMLResponse("<h1>前端文件未找到</h1>", status_code=404)


# ================= API路由 =================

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
):
    """
    上传Excel/CSV文件，准备review
    返回review_id和总步骤数，前端随后通过SSE获取进度

    多文件review：文件按上传顺序逐个review（一个review完再review下一个），
    每个文件独立生成session和AIReviewRecord（履历に1ファイル=1セッションで表示される）
    これにより1回のレビュー内のLLM並列数をMAX_PARALLEL_LLM_CALLSに保ちつつ、
    複数帳票をキューのように順次処理できる

    SWIレビュー（ファイル名にSWIを含むExcel）:
    - ログzip（.zip/.7z）をlog_filesで一緒にアップロードし、
      log_map（JSON: {"Excelのインデックス": "ログファイルのインデックス"}）で
      Excelとログの対応関係を指定する
    - SWI成績書は「テスト項目」sheetのテストケース単位でチャンク分割し、
      備考にログの記載があるケースはログ画像を添付してAIレビューする

    スキルセット（レビュー番号バッチ）:
    - skill_files（ReviewRecord Excel）を同時アップロードすると チェーンモード:
      まず新しいレビュー番号でskillsを作成し、完了後に「その新スキルセット」で
      帳票レビューを自動開始する（ページを閉じてもバックグラウンドで継続）
    - skill_map（JSON: {"帳票のインデックス": "ReviewRecordのインデックス"}）で
      ReviewRecordと帳票を1対1で対応付ける（各帳票は自分のReviewRecordから生成した
      スキルセットのみでレビューされる）
    - skill_review_number を指定すると、そのレビュー番号のスキルセットでレビューする
      （未指定時は最新バッチ。複数ユーザーの同時スキル作成とは独立）

    Args:
        files: 上传的文件列表
        thinking_enabled: AI thinking模式开关（True=开启思考，False=直接输出）
        log_files: ログzipファイルのリスト（SWIレビュー用、任意）
        log_map: Excelとログzipの対応关系（JSON文字列、例: {"0": 0}）
        sheet_map: SWI成績書ごとのレビュー対象シート（JSON文字列、
                   例: {"0": ["5.テスト項目(…)"]}。未指定/空は全シート）
        skill_files: ReviewRecord Excelのリスト（同時アップロードで チェーンモード、任意）
        skill_map: 帳票とReviewRecordの対応关系（JSON文字列、例: {"0": 0, "1": 1}）
        skill_review_number: 使用するスキルセットのレビュー番号（任意）
    """
    if not files:
        raise HTTPException(status_code=400, detail="ファイルが選択されていません")

    # ファイルごとにchunkをグループ化（順次レビューの単位）
    file_groups: List[Dict] = []  # [{filename, chunks, num_chunks, total_steps, is_swi, auto_points, log_filename}]
    uploaded_filenames: List[str] = []

    # ---- ReviewRecord（skill作成用）の保存（チェーンモード） ----
    skill_saved_paths: List[str] = []
    if skill_files:
        for sf in skill_files:
            if not sf or not sf.filename:
                continue
            ext = os.path.splitext(sf.filename)[1].lower()
            if ext not in ('.xlsx', '.xlsm'):
                raise HTTPException(
                    status_code=400,
                    detail=f"ReviewRecordは.xlsx形式のみサポートされています: {sf.filename}"
                )
            content = await sf.read()
            # 同名のReviewRecordが複数あっても上書きしないよう連番を付与
            save_path = os.path.join(UPLOAD_DIR, f"rec{len(skill_saved_paths)}_{sf.filename}")
            with open(save_path, 'wb') as fh:
                fh.write(content)
            skill_saved_paths.append(save_path)
            logger.info(f"ReviewRecord保存（チェーン）: {sf.filename} ({len(content)} bytes)")

    # ---- skill_map: {"<帳票インデックス>": <ReviewRecordインデックス>} ----
    parsed_skill_map: Dict[int, int] = {}
    if skill_map:
        try:
            raw_skill_map = json.loads(skill_map)
            parsed_skill_map = {int(k): int(v) for k, v in raw_skill_map.items()}
            logger.info(f"ReviewRecord対応マップ: {parsed_skill_map}")
        except (json.JSONDecodeError, ValueError, TypeError) as e:
            logger.warning(f"skill_mapの解析に失敗（無視して続行）: {skill_map}, error={e}")

    # ---- ログzipの保存と対応解析 ----
    # log_map: {"<excel_index>": <log_index>}（前端から送信されるペアリング情報）
    parsed_log_map: Dict[int, int] = {}
    if log_map:
        try:
            raw_map = json.loads(log_map)
            parsed_log_map = {int(k): int(v) for k, v in raw_map.items()}
            logger.info(f"ログ対応マップ: {parsed_log_map}")
        except (json.JSONDecodeError, ValueError, TypeError) as e:
            logger.warning(f"log_mapの解析に失敗（無視して続行）: {log_map}, error={e}")

    # ---- sheet_map: {"<帳票インデックス>": ["sheet名", ...]}（SWIのレビュー対象シート） ----
    parsed_sheet_map: Dict[int, List[str]] = {}
    if sheet_map:
        try:
            raw_sheet_map = json.loads(sheet_map)
            parsed_sheet_map = {
                int(k): [str(s) for s in v] for k, v in raw_sheet_map.items() if v
            }
            logger.info(f"対象シートマップ: {parsed_sheet_map}")
        except (json.JSONDecodeError, ValueError, TypeError) as e:
            logger.warning(f"sheet_mapの解析に失敗（無視して続行）: {sheet_map}, error={e}")

    log_infos: List[Dict] = []  # [{filename, save_path}]
    if log_files:
        for lf in log_files:
            if not lf or not lf.filename:
                continue
            log_ext = os.path.splitext(lf.filename)[1].lower()
            if log_ext not in ('.zip', '.7z'):
                raise HTTPException(
                    status_code=400,
                    detail=f"ログファイルは.zipまたは.7z形式のみサポートされています: {lf.filename}"
                )
            log_bytes = await lf.read()
            # 同名のログzip（例: すべて「ログ.zip」）でも上書きしないよう一意な名前にする
            log_save_path = os.path.join(
                UPLOAD_DIR, f"log{len(log_infos)}_{uuid.uuid4().hex[:6]}_{lf.filename}"
            )
            with open(log_save_path, 'wb') as f:
                f.write(log_bytes)
            log_infos.append({"filename": lf.filename, "save_path": log_save_path})
            logger.info(f"ログファイル保存: {lf.filename} ({len(log_bytes)} bytes)")

    for file in files:
        filename = file.filename
        if not filename:
            continue

        ext = os.path.splitext(filename)[1].lower()
        if ext not in ALLOWED_EXTENSIONS:
            raise HTTPException(
                status_code=400,
                detail=f"サポートされていないファイル形式: {ext}"
            )

        content_bytes = await file.read()
        save_path = os.path.join(UPLOAD_DIR, filename)
        with open(save_path, 'wb') as f:
            f.write(content_bytes)

        file_index = len(file_groups)
        # この帳票に対応するReviewRecord（skill_mapで指定。無ければNone）
        skill_record_index = parsed_skill_map.get(file_index)

        # ---- SWI帳票かどうかでレビュー方式を分岐 ----
        if is_swi_file(filename):
            # SWIモード: テストケース単位のチャンク＋ログ画像添付
            log_finder = None
            log_filename = None
            if file_index in parsed_log_map:
                log_idx = parsed_log_map[file_index]
                if 0 <= log_idx < len(log_infos):
                    log_filename = log_infos[log_idx]["filename"]
                    log_finder = SWILogFinder(log_infos[log_idx]["save_path"])
                else:
                    logger.warning(f"ファイル {filename}: log_mapの参照先が不正 (log_idx={log_idx})")

            try:
                cases = read_swi_test_cases(
                    save_path, filename, parsed_sheet_map.get(file_index)
                )
                chunks, auto_points = build_swi_chunks(cases, filename, log_finder)
            finally:
                if log_finder is not None:
                    log_finder.close()

            uploaded_filenames.append(filename)
            file_groups.append({
                "filename": filename,
                "chunks": chunks,
                "num_chunks": len(chunks),
                # SWIケース並列レビュー: 1ケース=1LLM呼び出し（全スキル統合）のため総ステップ=ケース数
                "total_steps": len(chunks),
                "is_swi": True,
                "auto_points": auto_points,
                "log_filename": log_filename,
                "num_cases": len(cases),
                "skill_record_index": skill_record_index,
            })
            log_case_count = len([c for c in cases if c.log_mentioned])
            logger.info(f"SWIファイル {filename}: {len(cases)} テストケース（ログ言及{log_case_count}件）、"
                        f"{len(chunks)} チャンク、自動指摘 {len(auto_points)} 件、ログzip={log_filename}")
        else:
            # 従来モード（SWRA帳票等）: sheet単位のチャンク
            # 総ステップ数は使用スキルセット確定後に _finalize_file_groups で計算される
            chunks = read_excel_chunks(save_path, filename)
            uploaded_filenames.append(filename)
            file_groups.append({
                "filename": filename,
                "chunks": chunks,
                "num_chunks": len(chunks),
                "total_steps": 0,  # placeholder（スキル数×チャンク数を後で設定）
                "is_swi": False,
                "auto_points": [],
                "log_filename": None,
                "skill_record_index": skill_record_index,
            })
            logger.info(f"文件 {filename} 分为 {len(chunks)} 个chunk进行review")

    if not file_groups:
        raise HTTPException(status_code=400, detail="Excel/CSVファイルが含まれていません。")

    # 旧クライアント互換: skill_mapが無い場合は最初のReviewRecordを全ファイルに適用
    if skill_saved_paths and not parsed_skill_map:
        parsed_skill_map = {i: 0 for i in range(len(file_groups))}
        for g in file_groups:
            g["skill_record_index"] = 0

    # ---- レビュー番号/スキルセット確定とタスク作成 ----
    # 清理旧的已完结任务，防止内存无限增长
    _cleanup_finished_tasks()

    review_id = str(uuid.uuid4())

    # ===== チェーンモード: ReviewRecord同時アップロード（スキル作成 → 新スキルでレビュー） =====
    used_record_indices = sorted({
        i for i in parsed_skill_map.values() if 0 <= i < len(skill_saved_paths)
    })
    if skill_saved_paths and used_record_indices:
        # レビュー番号を採番してスキル作成タスクを起動し、完了後にその新スキルセットで
        # レビューを自動開始する（ページを閉じてもバックグラウンドで継続）
        review_number = generate_review_number()
        batch_dir = batch_dir_for(review_number)
        # ReviewRecordが複数ある場合は、バッチ内にReviewRecordごとのサブディレクトリを作成し
        # 帳票ごとに「自分のReviewRecord」から生成したスキルだけを使う
        multi_record = len(used_record_indices) > 1
        record_dirs: Dict[int, str] = {}
        for ridx in used_record_indices:
            record_dirs[ridx] = (
                os.path.join(batch_dir, f"record_{ridx}") if multi_record else batch_dir
            )
        used_paths = [skill_saved_paths[i] for i in used_record_indices]
        used_out_dirs = {pos: record_dirs[ridx] for pos, ridx in enumerate(used_record_indices)}
        skill_task_id = _create_skill_task(
            filenames=[_record_display_name(p) for p in used_paths],
            review_number=review_number,
            chained_review_id=review_id,
        )
        # レビュー側は waiting_skills 状態で登録（総ステップ数はスキル数確定後に計算）
        _create_review_task(
            review_id, file_groups, uploaded_filenames,
            skills=[], thinking_enabled=thinking_enabled,
            skill_review_number=review_number,
            status="waiting_skills", skill_task_id=skill_task_id,
            review_number=review_number,
            skill_record_dirs=record_dirs,
        )
        _start_skill_generation_thread(skill_task_id, used_paths, used_out_dirs)
        logger.info(f"チェーンモード: スキルセット {review_number} 作成後に "
                    f"{len(file_groups)} ファイルのレビューを自動開始します"
                    f"（ReviewRecord {len(used_paths)}件、review_id={review_id}）")
        return {
            "review_id": review_id,
            "skill_task_id": skill_task_id,
            "review_number": review_number,
            "skill_review_number": review_number,
            "chained": True,
            "total_steps": 0,  # スキル作成完了後に確定（review_startイベントで通知）
            "num_files": len(file_groups),
            "filenames": uploaded_filenames,
            "file_groups": [
                {
                    "filename": g["filename"],
                    "num_chunks": g["num_chunks"],
                    "is_swi": g.get("is_swi", False),
                    "log_filename": g.get("log_filename"),
                    "num_cases": g.get("num_cases"),
                }
                for g in file_groups
            ],
        }

    # ===== 通常モード: 使用するスキルセットを確定してレビュー開始 =====
    if skill_review_number:
        # 指定されたレビュー番号のスキルセットでレビュー（他ユーザー作成バッチと独立）
        bdir = batch_dir_for(skill_review_number)
        if not os.path.isdir(bdir) or not any(f.endswith('.md') for f in os.listdir(bdir)):
            raise HTTPException(
                status_code=400,
                detail=f"指定されたスキルセット（レビュー番号 {skill_review_number}）が見つかりません"
            )
        task_skills = load_skills(bdir)
        if not task_skills:
            raise HTTPException(
                status_code=400,
                detail=f"スキルセット {skill_review_number} に有効なskillがありません"
            )
    else:
        # 未指定時は最新バッチのスキルセット
        task_skills, skill_review_number = load_latest_skills(SKILL_DIR)

    total_steps = _finalize_file_groups(file_groups, task_skills)
    # このレビュー固有のレビュー番号（履歴識別用。スキルセット番号とは別で毎回新規採番）
    review_number = generate_review_number()
    _create_review_task(
        review_id, file_groups, uploaded_filenames,
        task_skills, thinking_enabled,
        skill_review_number=skill_review_number,
        review_number=review_number,
    )

    # 在后台线程中启动review（页面关闭后任务继续在后台执行）
    # 複数ファイルは順次処理：1ファイルのレビューが完了（session保存・Excel生成）してから次へ
    threading.Thread(target=_execute_review, args=(review_id,),
                     name=f"review-{review_id[:8]}", daemon=True).start()

    skill_names = [s.cause_category for s in task_skills]
    num_skills = len(task_skills) if task_skills else 1
    parallel_workers = max(1, min(MAX_PARALLEL_LLM_CALLS, max(g["total_steps"] for g in file_groups)))

    return {
        "review_id": review_id,
        "total_steps": total_steps,
        "num_files": len(file_groups),
        "file_groups": [
            {
                "filename": g["filename"],
                "num_chunks": g["num_chunks"],
                "total_steps": g["total_steps"],
                "is_swi": g.get("is_swi", False),
                "log_filename": g.get("log_filename"),
                "num_cases": g.get("num_cases"),
            }
            for g in file_groups
        ],
        "num_chunks": file_groups[0]["num_chunks"],
        "num_skills": num_skills,
        "parallel_workers": parallel_workers,
        "skill_names": skill_names,
        "skill_review_number": skill_review_number,
        "review_number": review_number,
        "filenames": uploaded_filenames
    }


@app.post("/api/swi-sheets")
async def list_swi_sheets(file: UploadFile = File(...)):
    """
    SWI成績書のレビュー対象シート（テスト項目）名一覧を返す
    （フロントの「対象シート」選択用。ファイル選択時に呼ばれる）
    """
    if not file or not file.filename:
        raise HTTPException(status_code=400, detail="ファイルが指定されていません")
    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in ('.xlsx', '.xlsm'):
        raise HTTPException(status_code=400, detail="SWI成績書は.xlsx形式のみ対応しています")
    data = await file.read()
    try:
        sheets = list_swi_sheets_from_bytes(data)
    except Exception as e:
        logger.error(f"SWIシート一覧の取得に失敗（{file.filename}）: {e}")
        raise HTTPException(status_code=400, detail="シート一覧の取得に失敗しました")
    return {"filename": file.filename, "sheets": sheets}


@app.get("/api/review-stream/{review_id}")
async def review_stream(review_id: str):
    """
    SSE流式推送review进度
    前端通过EventSource连接此端点，实时接收进度更新
    页面关闭后重连时，队列中缓冲的消息（进度・指摘）会按顺序重放
    """
    if review_id not in review_tasks:
        raise HTTPException(status_code=404, detail="レビューIDが見つかりません")

    task = review_tasks[review_id]
    task_queue = task["queue"]

    async def event_generator():
        while True:
            try:
                # 从队列中获取消息（在executor中运行阻塞调用）
                msg = await asyncio.get_event_loop().run_in_executor(None, lambda: task_queue.get(timeout=0.5))
                yield f"data: {json.dumps(msg, ensure_ascii=False)}\n\n"

                # 如果是完成、错误或取消消息，结束流
                if msg.get("type") in ("complete", "error", "cancelled"):
                    break

            except Empty:
                # 队列空，发送心跳保持连接
                status = task.get("status", "unknown")
                yield f"data: {json.dumps({'type': 'heartbeat', 'status': status}, ensure_ascii=False)}\n\n"
                # 如果任务已完成但队列空了（可能结果已被取走），发送结果
                if status in ("completed", "error", "cancelled") and task.get("result"):
                    result = task["result"]
                    yield f"data: {json.dumps(result, ensure_ascii=False)}\n\n"
                    break
                await asyncio.sleep(0.1)

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "Connection": "keep-alive",
            "X-Accel-Buffering": "no"  # nginx不缓冲
        }
    )


# ================= Skill作成API（ReviewRecord → skills自動生成） =================
# AIレビュー前にReviewRecord Excelをアップロードし、原因区分ごとのreview skillを
# LLMで自動生成する（skill制作手順.txtの工程1〜5をシステム化）
#
# スキルセットは「レビュー番号」ごとのバッチディレクトリに保存されるため、
# 複数ユーザーが同時に作成しても相互に上書きされない。
# 生成はバックグラウンドスレッドで実行され、ページを閉じても継続する。
# 進捗イベントは events リストに蓄積され、SSEはインデックスで再生する
# （ページ再読み込み後に再接続しても最初から全イベントを再現できる）
skill_tasks: Dict[str, Dict] = {}  # {task_id: {events, status, result, review_number, chained_review_id, cancel_event, filenames, created_at}}

# 完了済みskill生成タスクの最大保持数（メモリ保護）
MAX_FINISHED_SKILL_TASKS = 10


def _record_display_name(path: str) -> str:
    """保存時に付与した連番プレフィックス（rec0_等）を除いた表示用ファイル名"""
    name = os.path.basename(path)
    if name.startswith("rec") and "_" in name:
        prefix, rest = name.split("_", 1)
        if prefix[3:].isdigit():
            return rest
    return name


def _create_skill_task(filenames: List[str], review_number: str,
                       chained_review_id: str = None) -> str:
    """skill生成タスクの状態エントリを作成し、task_idを返す（実行スレッドは別途起動）"""
    # 古い完了済みタスクをクリーンアップ（メモリ保護、直近N件のみ保持）
    finished_ids = [
        tid for tid, t in skill_tasks.items()
        if t.get("status") in ("completed", "error", "cancelled")
    ]
    if len(finished_ids) > MAX_FINISHED_SKILL_TASKS:
        finished_ids.sort(key=lambda tid: skill_tasks[tid].get("created_at", ""))
        for tid in finished_ids[:len(finished_ids) - MAX_FINISHED_SKILL_TASKS]:
            skill_tasks.pop(tid, None)
            logger.info(f"已清理旧的完结skill生成任务: {tid}")

    task_id = str(uuid.uuid4())
    skill_tasks[task_id] = {
        "events": [],           # SSE再生用のイベント蓄積（インデックスで差分取得）
        "status": "pending",    # pending -> running -> completed/error/cancelled
        "result": None,
        "review_number": review_number,          # このタスクで作成するスキルセットのレビュー番号
        "chained_review_id": chained_review_id,  # 生成完了後に自動レビュー開始するreview_id（任意）
        "cancel_event": threading.Event(),
        "filenames": filenames,
        "created_at": now_cst().isoformat(),
    }
    return task_id


def _notify_skill_event(task_id: str, evt: str, payload: Dict):
    """skill生成タスクにイベントを追加する（SSEがeventsリストから読み取る）"""
    task = skill_tasks.get(task_id)
    if task is None:
        return
    msg = dict(payload)
    msg["type"] = evt
    msg.setdefault("review_number", task.get("review_number"))
    task["events"].append(msg)


def _start_skill_generation_thread(task_id: str, file_paths: List[str],
                                   out_dirs: Dict[int, str] = None):
    """skill生成をバックグラウンドスレッドで起動する（ページを閉じても継続）

    out_dirs: {file_paths内の位置: 出力先ディレクトリ}
              ReviewRecordごとにスキルセットを分ける場合に指定する
              （未指定時は全ReviewRecordをまとめて1バッチに生成）"""
    threading.Thread(
        target=_run_skill_generation, args=(task_id, file_paths, out_dirs),
        name=f"skill-gen-{task_id[:8]}", daemon=True,
    ).start()


def _run_skill_generation(task_id: str, file_paths: List[str],
                          out_dirs: Dict[int, str] = None):
    """skill生成をバックグラウンド実行する。
    レビュー番号バッチディレクトリに書き出すため他ユーザーのスキルセットと競合しない。
    チェーン指定（chained_review_id）がある場合、生成成功後に「その新スキルセット」で
    レビューを自動開始する"""
    global review_skills
    task = skill_tasks[task_id]
    review_number = task["review_number"]
    chained_review_id = task.get("chained_review_id")

    def notify(evt: str, payload: Dict):
        _notify_skill_event(task_id, evt, payload)

    try:
        # 開始前にキャンセルチェック（キャンセル処理はcancel端点で実施済み）
        if task["cancel_event"].is_set() or task["status"] == "cancelled":
            return

        task["status"] = "running"
        if out_dirs:
            # ReviewRecordごとに独立したスキルセットを生成（1ファイル=1 ReviewRecord）
            result = {
                "review_number": review_number,
                "categories": [], "skills": [], "errors": [], "records": [],
            }
            for pos, path in enumerate(file_paths):
                if task["cancel_event"].is_set() or task["status"] == "cancelled":
                    return
                out_dir = out_dirs.get(pos)
                if len(file_paths) > 1:
                    notify("record_start", {
                        "index": pos,
                        "total": len(file_paths),
                        "filename": _record_display_name(path),
                    })
                record_result = generate_skills_from_records(
                    llm_service, [path],
                    progress_callback=notify,
                    cancel_event=task["cancel_event"],
                    review_number=review_number,
                    output_dir=out_dir,
                )
                result["categories"].extend(record_result.get("categories", []))
                result["skills"].extend(record_result.get("skills", []))
                result["errors"].extend(record_result.get("errors", []))
                result["records"].append({
                    "index": pos,
                    "filename": _record_display_name(path),
                    "skills": len(record_result.get("skills", [])),
                    "errors": record_result.get("errors", []),
                })
        else:
            result = generate_skills_from_records(
                llm_service, file_paths,
                progress_callback=notify,
                cancel_event=task["cancel_event"],
                review_number=review_number,
            )
        # 生成中にキャンセルされた場合、部分結果は破棄する
        if task["cancel_event"].is_set() or task["status"] == "cancelled":
            return

        # 生成skillのロード検証（ReviewRecordごとの出力先を全て検証）
        if out_dirs:
            loaded_count = 0
            for pos in range(len(file_paths)):
                target_dir = out_dirs.get(pos)
                if target_dir:
                    count, _causes = verify_generated_skills(target_dir)
                    loaded_count += count
        else:
            loaded_count, _causes = verify_generated_skills(batch_dir_for(review_number))
        # 最新スキルセットキャッシュを更新（実行中タスクのスキルには影響しない）
        review_skills, _latest = load_latest_skills(SKILL_DIR)
        logger.info(f"skill生成完了 [{review_number}]: {len(result['skills'])}件生成、"
                    f"{loaded_count}件ロード検証OK")
        result["loaded_skills"] = loaded_count
        task["status"] = "completed"
        task["result"] = {"type": "complete", **result}
        notify("complete", result)

        # チェーン指定時: 生成した新スキルセットでレビューを自動開始
        if chained_review_id:
            _start_chained_review(chained_review_id)
    except Exception as e:
        # キャンセルに起因する中断はキャンセル扱い（cancel端点で処理済み）
        if task["cancel_event"].is_set() or task["status"] == "cancelled":
            logger.info(f"skill生成タスク {task_id} はキャンセルされました")
            return
        logger.error(f"skill生成タスク {task_id} でエラー: {e}")
        task["status"] = "error"
        error_result = {"type": "error", "message": "skill生成中にエラーが発生しました"}
        task["result"] = error_result
        notify("error", {"message": error_result["message"]})
        # チェーン指定時: 紐づくレビューをエラー終了させる
        if chained_review_id:
            _finish_chained_review(
                chained_review_id,
                error_message="skill生成に失敗したため、レビューを開始できませんでした"
            )


def _start_chained_review(review_id: str):
    """skill生成完了後、その新スキルセットで waiting_skills 状態のレビューを開始する"""
    rt = review_tasks.get(review_id)
    if rt is None or rt.get("status") != "waiting_skills":
        return  # レビューが取消済み等の場合は何もしない

    record_dirs = rt.get("skill_record_dirs") or {}
    fallback_skills = None
    fallback_loaded = False
    any_skills = False
    for g in rt["file_groups"]:
        ridx = g.get("skill_record_index")
        group_skills = []
        if ridx is not None and ridx in record_dirs:
            # この帳票に対応するReviewRecordから生成したスキルセットのみを使う
            group_skills = load_skills(record_dirs[ridx])
        if not group_skills:
            # 対応付けが無い/生成失敗時は最新スキルセットへフォールバック
            if not fallback_loaded:
                fallback_skills, _num = load_latest_skills(SKILL_DIR)
                fallback_loaded = True
            group_skills = fallback_skills or []
        g["skills"] = group_skills
        any_skills = any_skills or bool(group_skills)

    if not any_skills:
        _finish_chained_review(
            review_id, error_message="生成されたスキルセットのロードに失敗しました"
        )
        return

    # 総ステップ数確定（非SWI: スキル数×チャンク数、SWI: ケース数で確定済み）
    total_steps = _finalize_file_groups(rt["file_groups"], [])
    first_skills = rt["file_groups"][0]["skills"]
    rt["skills"] = []
    rt["skill_names"] = [s.cause_category for s in first_skills]
    rt["num_skills"] = len(first_skills)
    rt["total_steps"] = total_steps
    rt["parallel_workers"] = max(
        1, min(MAX_PARALLEL_LLM_CALLS, max(g["total_steps"] for g in rt["file_groups"]))
    )
    logger.info(f"チェーンレビュー開始: {review_id}（スキルセット {rt['skill_review_number']}、"
                f"{len(record_dirs)} ReviewRecord、総ステップ {total_steps}）")
    threading.Thread(
        target=_execute_review, args=(review_id,),
        name=f"review-{review_id[:8]}", daemon=True,
    ).start()


def _finish_chained_review(review_id: str, cancelled: bool = False, error_message: str = None):
    """waiting_skills 状態のチェーンレビューをキャンセル/エラーで終了させる"""
    rt = review_tasks.get(review_id)
    if rt is None or rt.get("status") != "waiting_skills":
        return
    if cancelled:
        rt["status"] = "cancelled"
        result = {
            "type": "cancelled",
            "message": "skill生成がキャンセルされたため、レビューもキャンセルされました",
        }
    else:
        rt["status"] = "error"
        result = {
            "type": "error",
            "message": error_message or "skill生成に失敗したため、レビューを開始できませんでした",
        }
    rt["error_message"] = result["message"]
    rt["result"] = result
    rt["queue"].put(result)


@app.post("/api/skills/generate")
async def generate_skills_endpoint(files: List[UploadFile] = File(...)):
    """
    ReviewRecord Excelをアップロードしてskillsを自動生成する
    （指摘・原因区分・対策の3列を持つレビュー記録Excel）
    生成はバックグラウンドで実行され、進捗はSSEで取得する
    """
    if not files:
        raise HTTPException(status_code=400, detail="ReviewRecordファイルを指定してください")

    saved_paths: List[str] = []
    filenames: List[str] = []
    for f in files:
        if not f or not f.filename:
            continue
        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in ('.xlsx', '.xlsm'):
            raise HTTPException(
                status_code=400,
                detail=f"ReviewRecordは.xlsx形式のみサポートされています: {f.filename}"
            )
        content = await f.read()
        save_path = os.path.join(UPLOAD_DIR, f.filename)
        with open(save_path, 'wb') as fh:
            fh.write(content)
        saved_paths.append(save_path)
        filenames.append(f.filename)
        logger.info(f"ReviewRecord保存: {f.filename} ({len(content)} bytes)")

    if not saved_paths:
        raise HTTPException(status_code=400, detail="有効なReviewRecordファイルがありません")

    # レビュー番号を採番してskill生成タスクを起動
    # （スキルは SKILL_DIR/<レビュー番号>/ バッチに保存され、既存スキルセットを上書きしない）
    review_number = generate_review_number()
    task_id = _create_skill_task(filenames, review_number)
    _start_skill_generation_thread(task_id, saved_paths)

    return {"task_id": task_id, "review_number": review_number, "filenames": filenames}


@app.get("/api/skills/generate-stream/{task_id}")
async def skill_generate_stream(task_id: str, after: int = 0):
    """
    skill生成の進捗をSSEで流す（parse_done/category_start/category_complete/complete/error）
    イベントはeventsリストに蓄積されるため、接続時に after 以降を再生できる。
    ページを閉じて開き直した場合も最初（after=0）から全イベントで進捗表示を復元できる
    """
    if task_id not in skill_tasks:
        raise HTTPException(status_code=404, detail="skill生成タスクが見つかりません")

    task = skill_tasks[task_id]

    async def event_generator():
        idx = max(0, after)
        while True:
            events = task["events"]
            if idx < len(events):
                msg = events[idx]
                idx += 1
                yield f"data: {json.dumps(msg, ensure_ascii=False)}\n\n"
                if msg.get("type") in ("complete", "error", "cancelled"):
                    return
                continue
            # 新しいイベントが無い: ハートビートで接続維持
            status = task.get("status", "unknown")
            yield f"data: {json.dumps({'type': 'heartbeat', 'status': status}, ensure_ascii=False)}\n\n"
            if status in ("completed", "error", "cancelled") and task.get("result"):
                # 終了済みだが終了イベントが未受信の場合（接続直後に完了した場合等）は結果を送って終了
                yield f"data: {json.dumps(task['result'], ensure_ascii=False)}\n\n"
                return
            await asyncio.sleep(0.3)

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "Connection": "keep-alive",
            "X-Accel-Buffering": "no",
        }
    )


@app.get("/api/skills/tasks")
async def list_skill_tasks():
    """skill生成タスクの一覧（履歴ページでレビュー番号付きカードとして表示・再接続用）"""
    result = []
    for task_id, t in skill_tasks.items():
        r = t.get("result")
        # resultはskill本文を含むため、履歴一覧用には統計情報のみ抽出する
        result_summary = None
        if r:
            result_summary = {
                "type": r.get("type"),
                "skills_count": len(r.get("skills", []) or []),
                "loaded_skills": r.get("loaded_skills", 0),
                "errors_count": len(r.get("errors", []) or []),
                "message": r.get("message"),
            }
        result.append({
            "task_id": task_id,
            "status": t.get("status", "unknown"),
            "review_number": t.get("review_number"),
            "filenames": t.get("filenames", []),
            "chained_review_id": t.get("chained_review_id"),
            "created_at": t.get("created_at"),
            "result": result_summary,
        })
    return result


@app.get("/api/skills/tasks/{task_id}")
async def get_skill_task(task_id: str):
    """skill生成タスクの状態取得（ページ再読み込み後の再接続・履歴表示用）"""
    if task_id not in skill_tasks:
        raise HTTPException(status_code=404, detail="skill生成タスクが見つかりません")
    t = skill_tasks[task_id]
    return {
        "task_id": task_id,
        "status": t.get("status", "unknown"),
        "review_number": t.get("review_number"),
        "filenames": t.get("filenames", []),
        "chained_review_id": t.get("chained_review_id"),
        "result": t.get("result"),
    }


@app.post("/api/skills/generate/{task_id}/cancel")
async def cancel_skill_task(task_id: str):
    """
    skill生成タスクをキャンセルする
    チェーン（生成後レビュー）指定のタスクの場合、紐づくレビューもキャンセルされる
    """
    if task_id not in skill_tasks:
        raise HTTPException(status_code=404, detail="skill生成タスクが見つかりません")

    task = skill_tasks[task_id]
    status = task.get("status")
    if status in ("completed", "error", "cancelled"):
        raise HTTPException(
            status_code=400,
            detail=f"このskill生成は既に終了しているためキャンセルできません（状態: {status}）"
        )

    task["cancel_event"].set()
    task["status"] = "cancelled"
    cancel_result = {"type": "cancelled", "message": "skill生成はキャンセルされました"}
    task["result"] = cancel_result
    _notify_skill_event(task_id, "cancelled", {"message": cancel_result["message"]})

    # チェーン先のレビュー（waiting_skills状態）もキャンセル
    chained_review_id = task.get("chained_review_id")
    if chained_review_id:
        _finish_chained_review(chained_review_id, cancelled=True)

    logger.info(f"skill生成タスク取消: {task_id}（レビュー番号 {task.get('review_number')}）")
    return {
        "message": "skill生成をキャンセルしました",
        "task_id": task_id,
        "status": "cancelled",
    }


# ================= Review任务管理API（后台任务可见・取消用） =================

@app.get("/api/review-tasks")
async def list_review_tasks():
    """
    获取所有review任务的状态一览（运行中/完结）
    前端在履历页合并显示：运行中任务 + 已完成的session
    """
    result = []
    for rid, t in review_tasks.items():
        result.append({
            "id": rid,
            "status": t.get("status", "unknown"),
            "filenames": t.get("filenames", []),
            "created_at": t.get("created_at"),
            "total_steps": t.get("total_steps", 0),
            "completed_steps": t.get("completed_steps", 0),
            "num_files": t.get("num_files", len(t.get("filenames", [])) or 1),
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
        })
    return result


@app.get("/api/review-tasks/{review_id}")
async def get_review_task(review_id: str):
    """
    获取指定review任务的详情（含已生成的部分指摘、进度快照、milestone初始化信息）
    用于履历页点击运行中任务后恢复进度显示并重连SSE
    多ファイルレビューの場合、num_chunks/file_total_steps/file_completed_stepsは
    「現在レビュー中のファイル」の値（milestone再初期化用）
    """
    if review_id not in review_tasks:
        raise HTTPException(status_code=404, detail="レビューIDが見つかりません")

    t = review_tasks[review_id]
    return {
        "id": review_id,
        "status": t.get("status", "unknown"),
        "filenames": t.get("filenames", []),
        "created_at": t.get("created_at"),
        "total_steps": t.get("total_steps", 0),
        "num_files": t.get("num_files", len(t.get("filenames", [])) or 1),
        "current_file_index": t.get("current_file_index", 0),
        "num_chunks": t.get("num_chunks", 0),
        "file_total_steps": t.get("file_total_steps", 0),
        "file_completed_steps": t.get("file_completed_steps", 0),
        "num_skills": t.get("num_skills", 0),
        "skill_names": t.get("skill_names", []),
        # 現在レビュー中ファイルのスキルセット（ReviewRecordごとに異なる場合がある）
        "current_file_skill_names": t.get("current_file_skill_names", t.get("skill_names", [])),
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


@app.post("/api/review-tasks/{review_id}/cancel")
async def cancel_review_task(review_id: str):
    """
    取消运行中的review任务
    设置取消事件后，未开始的LLM调用会被跳过，运行中的调用完成后结果被丢弃，
    不会保存session也不会生成AIReviewRecord Excel
    """
    if review_id not in review_tasks:
        raise HTTPException(status_code=404, detail="レビューIDが見つかりません")

    task = review_tasks[review_id]
    status = task.get("status")

    if status in ("completed", "error", "cancelled"):
        raise HTTPException(status_code=400, detail=f"このレビューは既に終了しているためキャンセルできません（状態: {status}）")

    # 设置取消事件（后台线程检测到后中断未执行的任务）
    task["cancel_event"].set()
    task["status"] = "cancelled"

    # waiting_skills（スキル作成中のチェーンレビュー）の場合、紐づくskill生成タスクもキャンセル
    skill_task_id = task.get("skill_task_id")
    if status == "waiting_skills" and skill_task_id and skill_task_id in skill_tasks:
        st = skill_tasks[skill_task_id]
        if st.get("status") not in ("completed", "error", "cancelled"):
            st["cancel_event"].set()
            st["status"] = "cancelled"
            st["result"] = {"type": "cancelled", "message": "skill生成はキャンセルされました"}
            _notify_skill_event(skill_task_id, "cancelled",
                                {"message": "skill生成はキャンセルされました"})

    # 推送取消消息给已连接的SSE客户端
    cancel_result = {
        "type": "cancelled",
        "message": "レビューはキャンセルされました"
    }
    task["result"] = cancel_result
    task["queue"].put(cancel_result)

    logger.info(f"Review任务取消请求: {review_id}")

    return {
        "message": "レビューをキャンセルしました",
        "review_id": review_id,
        "status": "cancelled"
    }


# ================= 旧版同步接口（向后兼容） =================

@app.post("/api/upload-and-review", response_model=ReviewResponse)
async def upload_and_review(files: List[UploadFile] = File(...), thinking_enabled: bool = Form(True)):
    """
    上传Excel/CSV文件并生成AI指摘（同步版本，可能超时）
    推荐使用 /api/upload + /api/review-stream 代替

    Args:
        files: 上传的文件列表
        thinking_enabled: AI thinking模式开关（True=开启思考，False=直接输出）
    """
    if not files:
        raise HTTPException(status_code=400, detail="ファイルが選択されていません")

    all_chunks: List[ExcelChunk] = []
    uploaded_filenames: List[str] = []

    for file in files:
        filename = file.filename
        if not filename:
            continue

        ext = os.path.splitext(filename)[1].lower()
        if ext not in ALLOWED_EXTENSIONS:
            raise HTTPException(
                status_code=400,
                detail=f"サポートされていないファイル形式: {ext}"
            )

        content_bytes = await file.read()
        save_path = os.path.join(UPLOAD_DIR, filename)
        with open(save_path, 'wb') as f:
            f.write(content_bytes)

        chunks = read_excel_chunks(save_path, filename)
        uploaded_filenames.append(filename)
        all_chunks.extend(chunks)
        logger.info(f"文件 {filename} 分为 {len(chunks)} 个chunk进行review")

    if not all_chunks:
        raise HTTPException(status_code=400, detail="Excel/CSVファイルが含まれていません。")

    if review_skills:
        all_points = llm_service.generate_review_by_chunks(all_chunks, review_skills, thinking_enabled=thinking_enabled)
    else:
        all_points = llm_service.generate_review_generic_chunks(all_chunks)

    # 生成AIReviewRecord（先于session保存，以便session记录Excel文件名）
    record_excel_path = None
    record_excel_filename = None
    try:
        source_filename = uploaded_filenames[0] if uploaded_filenames else "unknown"
        review_date = now_cst()
        record_excel_path = generate_review_record(
            points=all_points,
            source_filename=source_filename,
            review_date=review_date,
            output_dir=UPLOAD_DIR
        )
        record_excel_filename = os.path.basename(record_excel_path)
        logger.info(f"AIReviewRecord Excel生成成功: {record_excel_filename}")
    except Exception as e:
        logger.error(f"AIReviewRecord Excel生成失败: {str(e)}")

    session_id = str(uuid.uuid4())
    session = ReviewSession(
        id=session_id,
        files=uploaded_filenames,
        points=all_points,
        record_excel_filename=record_excel_filename
    )
    storage_service.save_session(session)

    file_count = len(uploaded_filenames)

    return ReviewResponse(
        session_id=session_id,
        points=all_points,
        total_count=len(all_points),
        message=f"{file_count} ファイルのレビューが完了しました。{len(all_points)} 件の指摘が生成されました。",
        record_excel_path=record_excel_path,
        record_excel_filename=record_excel_filename
    )


# ================= 其他API路由 =================

@app.get("/api/sessions")
async def get_all_sessions():
    """获取所有レビューセッション"""
    sessions = storage_service.get_all_sessions()
    result = []
    for session_id, session in sessions.items():
        status_counts = {
            "未対応": 0,
            "対応完了": 0,
            "修正不要": 0,
            "誤指摘": 0
        }
        for point in session.points:
            status_counts[point.status.value] += 1

        result.append({
            "id": session.id,
            "created_at": session.created_at,
            "files": session.files,
            "total_points": len(session.points),
            "status_counts": status_counts,
            "skill_review_number": getattr(session, "skill_review_number", None),
            "review_number": getattr(session, "review_number", None)
        })
    return result


@app.get("/api/sessions/{session_id}")
async def get_session(session_id: str):
    """获取指定レビューセッション"""
    session = storage_service.get_session(session_id)
    if not session:
        raise HTTPException(status_code=404, detail="セッションが見つかりません")
    return session


@app.put("/api/sessions/{session_id}/points/{point_id}/status")
async def update_point_status(session_id: str, point_id: str, request: UpdateStatusRequest):
    """更新指摘の対応状態"""
    point = storage_service.update_point_status(session_id, point_id, request.status)
    if not point:
        raise HTTPException(status_code=404, detail="指摘またはセッションが見つかりません")
    return {"message": f"指摘の状態を「{request.status.value}」に更新しました", "point": point}


@app.put("/api/sessions/{session_id}/points/bulk-status")
async def bulk_update_status(session_id: str, updates: List[UpdateStatusRequest]):
    """批量更新指摘状態"""
    results = []
    for update in updates:
        point = storage_service.update_point_status(session_id, update.point_id, update.status)
        if point:
            results.append({"point_id": update.point_id, "new_status": update.status.value})
    return {"updated": len(results), "results": results}


@app.delete("/api/sessions/{session_id}")
async def delete_session(session_id: str):
    """删除レビューセッション"""
    success = storage_service.delete_session(session_id)
    if not success:
        raise HTTPException(status_code=404, detail="セッションが見つかりません")
    return {"message": "セッションを削除しました"}


@app.get("/api/download-record/{filename}")
async def download_record_excel(filename: str):
    """下载AIReviewRecord Excel文件"""
    file_path = os.path.join(UPLOAD_DIR, filename)
    if not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="AIReviewRecordファイルが見つかりません")
    
    return FileResponse(
        path=file_path,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


if __name__ == "__main__":
    import uvicorn
    from config import SERVER_PORT
    uvicorn.run(app, host="0.0.0.0", port=SERVER_PORT)