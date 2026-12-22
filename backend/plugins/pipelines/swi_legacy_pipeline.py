#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWI 阶段历史兼容推理流水线插件 (ReviewPipelineProtocol 实现)。
完整继承 V1「1 テストケース = 1 LLM 呼び出し（全スキル統合・ケース並列）」架构与 location 规范化逻辑，
并无缝接入 SQLite 分片级断点续审与 RateController。
"""

import logging
import re
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List, Optional

from backend.contracts import (
    ALL_OFFICIAL_CAUSES,
    DocumentParseResult,
    DocumentStage,
    DomainSkillPack,
    ParsedChunk,
    PipelineExecutionContext,
    PointOutItem,
    ReviewStatus,
)
from backend.core.checkpoint_store import CheckpointStore
from backend.core.llm_client import LLMClient
from backend.core.rate_controller import RateController
from backend.exceptions import LLMRetryExhaustedError, WindowPausedInterrupt

logger = logging.getLogger(__name__)


def _normalize_swi_locations(points: List[PointOutItem], chunk: ParsedChunk) -> List[PointOutItem]:
    prefix = chunk.swi_location or ""
    if not prefix:
        return points
    m = re.search(r"（行(\d+)）\s*$", prefix)
    row_str = m.group(1) if m else None
    for p in points:
        loc = (p.location or "").strip()
        if not loc or loc == "不明":
            p.location = prefix
            continue
        if row_str and re.search(rf"行\s*{row_str}(?!\d)|(?<!\d){row_str}\s*行", loc):
            continue
        if chunk.sheet_name and chunk.sheet_name in loc:
            p.location = f"{loc}（行{row_str}）" if row_str else loc
        else:
            p.location = f"{prefix} {loc}"
    return points


def _normalize_category(raw_cat: str, allowed_categories: List[str]) -> str:
    if not allowed_categories:
        return raw_cat or ALL_OFFICIAL_CAUSES[0]
    val = (raw_cat or "").strip()
    if val in allowed_categories:
        return val
    for cat in allowed_categories:
        parts = cat.split("・")
        if any(part and (part in val or val in part) for part in parts):
            return cat
    return allowed_categories[0]


class SWILegacyPipeline:
    """SWI ケース並列审查流水线（遵循 ReviewPipelineProtocol）。"""

    stage: DocumentStage = DocumentStage.swi

    def __init__(
        self,
        llm_client: LLMClient,
        rate_controller: Optional[RateController] = None,
        checkpoint_store: Optional[CheckpointStore] = None,
    ):
        self.llm_client = llm_client
        self.rate_controller = rate_controller
        self.checkpoint_store = checkpoint_store

    def calculate_total_steps(
        self,
        parse_result: DocumentParseResult,
        skills: List[DomainSkillPack],
    ) -> int:
        return len(parse_result.chunks)

    def execute(
        self,
        parse_result: DocumentParseResult,
        skills: List[DomainSkillPack],
        ctx: PipelineExecutionContext,
    ) -> List[PointOutItem]:
        chunks = parse_result.chunks
        if not chunks:
            return []

        allowed_cats: List[str] = []
        for sk in skills:
            for c in sk.allowed_causes:
                if c not in allowed_cats:
                    allowed_cats.append(c)
        if not allowed_cats:
            allowed_cats = list(ALL_OFFICIAL_CAUSES)

        system_prompt = self._build_combined_system_prompt(skills, allowed_cats)

        done_map: Dict[str, List[PointOutItem]] = {}
        if self.checkpoint_store is not None:
            done_map = self.checkpoint_store.get_completed_chunks(ctx.review_id, ctx.file_index, "pass1")

        all_points: List[PointOutItem] = []
        if parse_result.auto_points:
            all_points.extend(parse_result.auto_points)
            if ctx.points_callback:
                ctx.points_callback(parse_result.auto_points, "SWI自動ルールチェック", parse_result.source_file)
        pending_chunks: List[ParsedChunk] = []
        completed_cases = 0
        error_cases = 0
        total_steps = len(chunks)
        skill_labels = [s.legacy_cause_category or s.display_name for s in skills] or ["SWI"]

        def _snapshot() -> List[Dict]:
            return [
                {
                    "skill": label,
                    "completed": completed_cases,
                    "errors": error_cases,
                    "total": total_steps,
                }
                for label in skill_labels
            ]

        for ch in chunks:
            if ch.chunk_id in done_map:
                cached = done_map[ch.chunk_id]
                all_points.extend(cached)
                completed_cases += 1
                if ctx.progress_callback:
                    ctx.progress_callback(completed_cases, total_steps, "全スキル統合", ch.label, len(cached), _snapshot())
            else:
                pending_chunks.append(ch)

        if not pending_chunks:
            return all_points

        max_workers = max(
            1,
            min(
                self.rate_controller.current_concurrency_limit() if self.rate_controller else 4,
                len(pending_chunks),
            ),
        )
        lock = threading.Lock()
        pause_hit = threading.Event()

        def _worker(chunk: ParsedChunk):
            if ctx.cancel_event is not None and ctx.cancel_event.is_set():
                return chunk, [], False, "", True
            if ctx.pause_requested_fn():
                pause_hit.set()
                return chunk, [], False, "", True

            user_prompt = self._build_case_user_prompt(chunk)
            try:
                parsed, _ = self.llm_client.call_json_with_retry(
                    system_prompt=system_prompt,
                    user_prompt=user_prompt,
                    label=f"SWI:{chunk.chunk_id}",
                    thinking_enabled=ctx.thinking_enabled,
                    images=chunk.images or None,
                    expect_list=True,
                    schedule_mode=ctx.schedule_mode,
                    cancel_event=ctx.cancel_event,
                )
            except WindowPausedInterrupt:
                pause_hit.set()
                return chunk, [], False, "", True
            except LLMRetryExhaustedError as exc:
                return chunk, [], True, str(exc), False

            items = [parsed] if isinstance(parsed, dict) else (parsed if isinstance(parsed, list) else [])
            pts: List[PointOutItem] = []
            for item in items:
                if not isinstance(item, dict):
                    continue
                pts.append(
                    PointOutItem(
                        id=str(uuid.uuid4()),
                        category=_normalize_category(str(item.get("category", "")), allowed_cats),
                        severity=str(item.get("severity", "中")),
                        location=str(item.get("location", "不明")),
                        description=str(item.get("description", "")),
                        suggestion=str(item.get("suggestion", "")),
                        status=ReviewStatus.pending,
                        source_chunk_id=chunk.chunk_id,
                        sheet_name=chunk.sheet_name,
                        pass_stage="pass1",
                    )
                )
            pts = _normalize_swi_locations(pts, chunk)
            return chunk, pts, False, "", False

        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            fmap = {pool.submit(_worker, ch): ch for ch in pending_chunks}
            for fut in as_completed(fmap):
                if ctx.cancel_event is not None and ctx.cancel_event.is_set():
                    break
                ch, pts, failed, err_msg, skipped = fut.result()
                if skipped:
                    continue
                if self.checkpoint_store is not None:
                    self.checkpoint_store.upsert_chunk_result(
                        ctx.review_id,
                        ctx.file_index,
                        ch.chunk_id,
                        "pass1",
                        "error" if failed else "done",
                        pts,
                        err_msg if failed else None,
                    )
                with lock:
                    completed_cases += 1
                    if failed:
                        error_cases += 1
                    step_now = completed_cases
                    snap = _snapshot()
                if failed and ctx.error_callback:
                    ctx.error_callback("全スキル統合", ch.label, err_msg, True)
                if pts and ctx.points_callback:
                    ctx.points_callback(pts, "全スキル統合", ch.label)
                if ctx.progress_callback:
                    ctx.progress_callback(step_now, total_steps, "全スキル統合", ch.label, len(pts), snap)
                all_points.extend(pts)

        if pause_hit.is_set():
            raise WindowPausedInterrupt("SWI 审查到达早间时间窗终点，已保存断点并挂起")
        return all_points

    @staticmethod
    def _build_combined_system_prompt(skills: List[DomainSkillPack], allowed_cats: List[str]) -> str:
        cat_list = "\n".join(f"- {c}" for c in allowed_cats)
        sections = []
        for idx, sk in enumerate(skills, start=1):
            sections.append(f"### スキル{idx}: {sk.display_name}\n{sk.skill_markdown}")
        skills_text = "\n\n".join(sections) if sections else "テスト結果と期待出力・ログ証跡の整合性を確認すること。"
        return (
            "あなたは経験豊富なソフトウェア品質保証エンジニアです。\n"
            "SWIソフトウェア個別試験のテストケース1件をレビューし、明確な不備がある場合のみJSON配列を出力してください。\n"
            "問題がない場合は必ず [] を出力すること。\n\n"
            f"【適用カテゴリ一覧】:\n{cat_list}\n\n"
            f"{skills_text}\n\n"
            "【出力JSON形式】:\n"
            '[{"category":"カテゴリ一覧から選択","severity":"高/中/低","location":"シート名 テスト項目No（行番号）","description":"詳細","suggestion":"修正提案"}]'
        )

    @staticmethod
    def _build_case_user_prompt(chunk: ParsedChunk) -> str:
        img_note = ""
        if chunk.images:
            names = ", ".join(n for n, _ in chunk.images)
            img_note = f"\n\n【添付ログ画像】: {len(chunk.images)}枚（{names}）"
        return (
            "以下のSWIテストケース1件をレビューし、JSON配列のみ出力してください：\n\n"
            f"{chunk.text_content}{img_note}"
        )
