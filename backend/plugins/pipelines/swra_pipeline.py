#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWRA 多阶段审查推理流水线插件 (ReviewPipelineProtocol 实现)：
1. 阶段 1 (hard_rule)：执行所有加载 DomainSkillPack 附带的 Python 全表跨行确定性硬校验；
2. 阶段 2 (pass1)：单次融合 Domain Skill + 动态版式微清单聚焦扫描，支持 VOTE_SAMPLES (1 或 5)
   多轮自洽性投票与坐标锚点归桶（1/5丢弃、2/5低置信度标注、3/5基本可信、4~5/5高可信）；
3. 阶段 3 (cross_row，受 ENABLE_CROSS_ROW_PASS 隐藏开关控制)：基于 SheetSkeleton 紧凑骨架表执行宏观跨行一致性专审；
4. 阶段 4 (critic_kept，受 ENABLE_CRITIC_PASS 隐藏开关控制)：Pass-2 反方工程师挑刺复核与跨规则/跨分片去重合并。
"""

import json
import logging
import re
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List, Optional, Set, Tuple

from backend import config as app_config
from backend.contracts import (
    ALL_OFFICIAL_CAUSES,
    SWRA_REVIEWABLE_CAUSES,
    BlockLayoutType,
    DocumentParseResult,
    DocumentStage,
    DomainSkillPack,
    ParsedChunk,
    PipelineExecutionContext,
    PointOutItem,
    ReviewStatus,
    SheetSkeleton,
    SkillProviderProtocol,
)
from backend.core.checkpoint_store import CheckpointStore
from backend.core.llm_client import LLMClient
from backend.core.rate_controller import RateController
from backend.exceptions import LLMRetryExhaustedError, WindowPausedInterrupt

logger = logging.getLogger(__name__)

_ROW_NUM_PATTERNS = (
    re.compile(r"行\s*(\d+)"),
    re.compile(r"\bR(\d+)\b", re.IGNORECASE),
    re.compile(r"\b[A-Z]{1,3}(\d+)\b"),
)

_SWRA_POINTS_JSON_SCHEMA = {
    "name": "swra_review_points",
    "strict": False,
    "schema": {
        "type": "array",
        "items": {
            "type": "object",
            "properties": {
                "category": {"type": "string"},
                "severity": {"type": "string"},
                "location": {"type": "string"},
                "description": {"type": "string"},
                "suggestion": {"type": "string"},
                "rule_ref": {"type": "string"},
            },
            "required": ["category", "severity", "location", "description", "suggestion"],
        },
    },
}

_SWRA_CRITIC_JSON_SCHEMA = {
    "name": "swra_critic_verdicts",
    "strict": False,
    "schema": {
        "type": "array",
        "items": {
            "type": "object",
            "properties": {
                "index": {"type": "integer"},
                "score": {"type": "integer"},
                "duplicate_of": {"type": ["integer", "null"]},
                "reason": {"type": "string"},
            },
            "required": ["index", "score"],
        },
    },
}


def extract_primary_row(location: str) -> Optional[int]:
    """从 location 字符串中提取主 Excel 行号，用于多轮投票坐标归桶。"""
    text = location or ""
    for pat in _ROW_NUM_PATTERNS:
        m = pat.search(text)
        if m:
            return int(m.group(1))
    return None


def _char_bigrams(text: str) -> Set[str]:
    cleaned = re.sub(r"[\s。、,.!！?？:：;；「」『』()（）\[\]【】]", "", text or "")
    if len(cleaned) < 2:
        return {cleaned} if cleaned else set()
    return {cleaned[i : i + 2] for i in range(len(cleaned) - 1)}


def _bigram_similarity(a: str, b: str) -> float:
    sa = _char_bigrams(a)
    sb = _char_bigrams(b)
    if not sa or not sb:
        return 0.0
    inter = len(sa & sb)
    union = len(sa | sb)
    return inter / union if union > 0 else 0.0


def normalize_swra_category(raw_cat: str, allowed_causes: List[str]) -> str:
    """将模型输出的 category 严格归一化至允许的 L5 正式原因区分列表。"""
    valid = allowed_causes or list(SWRA_REVIEWABLE_CAUSES)
    val = (raw_cat or "").strip()
    if val in valid:
        return val
    for cat in valid:
        parts = cat.split("・")
        if any(part and (part in val or val in part) for part in parts):
            return cat
    return valid[0]


def aggregate_voted_points(
    round_lists: List[List[PointOutItem]],
    vote_samples: int,
    min_keep: int,
) -> List[PointOutItem]:
    """
    坐标锚点语义归桶器 (Coordinate Bucketing)：
    将 N 轮独立采样的指摘按 (sheet_name, excel_row ±1, 同分类或描述2-gram重合>=0.35) 归桶计票。
    - vote_count < min_keep（如 1/5）：判定为单次随机幻觉直接丢弃；
    - vote_count == min_keep（如 2/5）：保留并冠以「【要確認・低確信(2/5)】」，confidence = vote_count / vote_samples；
    - vote_count >= 3：按 vote_count / vote_samples 赋值置信度，取桶内描述最详尽的一条输出。
    """
    if vote_samples <= 1:
        return round_lists[0] if round_lists else []

    buckets: List[Dict] = []

    for r_idx, pts in enumerate(round_lists):
        for pt in pts:
            sheet = (pt.sheet_name or "").strip()
            row = extract_primary_row(pt.location)
            matched_bucket = None

            for bk in buckets:
                # 同轮次不互相合并计票，只跨轮次累加票数
                if r_idx in bk["rounds"]:
                    continue
                if bk["sheet"] != sheet:
                    continue
                row_close = False
                if row is not None and bk["row"] is not None:
                    row_close = abs(row - bk["row"]) <= 1
                elif row is None and bk["row"] is None:
                    row_close = (pt.location.strip() == bk["rep"].location.strip())
                if not row_close:
                    continue

                same_cat = pt.category == bk["rep"].category
                sim = _bigram_similarity(pt.description, bk["rep"].description)
                if same_cat or sim >= 0.35:
                    matched_bucket = bk
                    break

            if matched_bucket is not None:
                matched_bucket["rounds"].add(r_idx)
                matched_bucket["items"].append(pt)
                if len(pt.description) + len(pt.suggestion) > len(matched_bucket["rep"].description) + len(
                    matched_bucket["rep"].suggestion
                ):
                    matched_bucket["rep"] = pt
            else:
                buckets.append(
                    {
                        "sheet": sheet,
                        "row": row,
                        "rounds": {r_idx},
                        "items": [pt],
                        "rep": pt,
                    }
                )

    kept: List[PointOutItem] = []
    for bk in buckets:
        votes = len(bk["rounds"])
        if votes < min_keep:
            continue
        rep: PointOutItem = bk["rep"].model_copy(deep=True)
        rep.vote_count = votes
        rep.confidence = round(min(1.0, votes / float(vote_samples)), 2)
        if votes == min_keep and vote_samples >= 3:
            prefix = f"【要確認・低確信({votes}/{vote_samples})】"
            if not rep.description.startswith(prefix):
                rep.description = f"{prefix} {rep.description}"
        kept.append(rep)
    return kept


class SWRAReviewPipeline:
    """SWRA 阶段多阶段插件化审查推理流水线（遵循 ReviewPipelineProtocol）。"""

    stage: DocumentStage = DocumentStage.swra

    def __init__(
        self,
        llm_client: LLMClient,
        skill_provider: Optional[SkillProviderProtocol] = None,
        rate_controller: Optional[RateController] = None,
        checkpoint_store: Optional[CheckpointStore] = None,
        enable_cross_row_pass: Optional[bool] = None,
        enable_critic_pass: Optional[bool] = None,
        vote_samples: Optional[int] = None,
        vote_temperature: Optional[float] = None,
        vote_min_keep: Optional[int] = None,
        critic_min_score: Optional[int] = None,
        enable_full_sheet_context: Optional[bool] = None,
    ):
        self.llm_client = llm_client
        self.skill_provider = skill_provider
        self.rate_controller = rate_controller
        self.checkpoint_store = checkpoint_store
        self._enable_cross_row_override = enable_cross_row_pass
        self._enable_critic_override = enable_critic_pass
        self._vote_samples_override = vote_samples
        self._vote_temp_override = vote_temperature
        self._vote_min_keep_override = vote_min_keep
        self._critic_min_score_override = critic_min_score
        self._enable_full_sheet_override = enable_full_sheet_context

    @property
    def enable_cross_row_pass(self) -> bool:
        return (
            app_config.ENABLE_CROSS_ROW_PASS
            if self._enable_cross_row_override is None
            else self._enable_cross_row_override
        )

    @property
    def enable_critic_pass(self) -> bool:
        return (
            app_config.ENABLE_CRITIC_PASS
            if self._enable_critic_override is None
            else self._enable_critic_override
        )

    @property
    def vote_samples(self) -> int:
        return max(
            1,
            app_config.VOTE_SAMPLES if self._vote_samples_override is None else self._vote_samples_override,
        )

    @property
    def vote_temperature(self) -> float:
        return (
            app_config.VOTE_TEMPERATURE
            if self._vote_temp_override is None
            else self._vote_temp_override
        )

    @property
    def vote_min_keep(self) -> int:
        return (
            app_config.VOTE_MIN_KEEP
            if self._vote_min_keep_override is None
            else self._vote_min_keep_override
        )

    @property
    def critic_min_score(self) -> int:
        return (
            app_config.CRITIC_MIN_SCORE
            if self._critic_min_score_override is None
            else self._critic_min_score_override
        )

    @property
    def enable_full_sheet_context(self) -> bool:
        if self._enable_full_sheet_override is not None:
            return self._enable_full_sheet_override
        if app_config.ENABLE_FULL_SHEET_CONTEXT:
            return True
        profile = getattr(self.llm_client, "profile", None)
        return bool(profile and getattr(profile, "context_strategy", "") == "full_sheet_prefix_cache")

    def calculate_total_steps(
        self,
        parse_result: DocumentParseResult,
        skills: List[DomainSkillPack],
    ) -> int:
        steps = len(parse_result.chunks)
        if self.enable_cross_row_pass:
            steps += len(parse_result.sheet_skeletons)
        return max(1, steps)

    def execute(
        self,
        parse_result: DocumentParseResult,
        skills: List[DomainSkillPack],
        ctx: PipelineExecutionContext,
    ) -> List[PointOutItem]:
        allowed_causes = self._resolve_allowed_causes(skills)
        domain_labels = [s.display_name for s in skills] or ["SWRA共通基礎"]

        # ---------- 阶段 1：Python 确定性全表硬规则校验 ----------
        raw_hard_points: List[PointOutItem] = list(parse_result.auto_points)
        for sk in skills:
            if sk.hard_rule_checker is not None:
                try:
                    found = sk.hard_rule_checker(parse_result)
                    raw_hard_points.extend(found)
                except Exception as exc:
                    logger.error("执行硬规则校验器失败 (%s): %s", sk.domain_id, exc)
        # 按 (review_id, file_index) 派生幂等 UUID：同一任务断点续审 ID 不变，跨批次重传同名文件绝不撞 SQLite 主键
        hard_points: List[PointOutItem] = []
        for idx_hp, hp in enumerate(raw_hard_points):
            scoped_hp = hp.model_copy(deep=True)
            scoped_hp.id = str(
                uuid.uuid5(
                    uuid.NAMESPACE_URL,
                    f"review:{ctx.review_id}:f{ctx.file_index}:{idx_hp}:{hp.id}",
                )
            )
            hard_points.append(scoped_hp)
        if hard_points and ctx.points_callback:
            ctx.points_callback(hard_points, "Python硬規則", "全シート検査")

        # ---------- 阶段 2：分片聚焦扫描（含 VOTE_SAMPLES 投票 + SQLite 断点跳过） ----------
        total_llm_units = len(parse_result.chunks) + (
            len(parse_result.sheet_skeletons) if self.enable_cross_row_pass else 0
        )
        total_steps = self.calculate_total_steps(parse_result, skills)
        completed_steps = 0
        succeeded_llm_steps = 0
        error_steps = 0
        last_fatal_error = ""
        state_lock = threading.Lock()
        pause_hit = threading.Event()

        def _snapshot() -> List[Dict]:
            return [
                {
                    "skill": label,
                    "completed": completed_steps,
                    "errors": error_steps,
                    "total": total_steps,
                }
                for label in domain_labels
            ]

        done_pass1: Dict[str, List[PointOutItem]] = {}
        if self.checkpoint_store is not None:
            done_pass1 = self.checkpoint_store.get_completed_chunks(ctx.review_id, ctx.file_index, "pass1")

        pass1_points: List[PointOutItem] = []
        pending_chunks: List[ParsedChunk] = []
        chunk_text_map: Dict[str, str] = {c.chunk_id: c.text_content for c in parse_result.chunks}
        sheet_context_map: Dict[str, str] = (
            self._build_sheet_full_context_map(parse_result.chunks) if self.enable_full_sheet_context else {}
        )

        for ch in parse_result.chunks:
            if ch.chunk_id in done_pass1:
                cached = done_pass1[ch.chunk_id]
                pass1_points.extend(cached)
                completed_steps += 1
                succeeded_llm_steps += 1
                if cached and ctx.points_callback and not self.enable_critic_pass:
                    ctx.points_callback(cached, "SWRAドメイン統合", ch.label)
                if ctx.progress_callback:
                    ctx.progress_callback(completed_steps, total_steps, "SWRAドメイン統合", ch.label, len(cached), _snapshot())
            else:
                pending_chunks.append(ch)

        if pending_chunks:
            max_workers = max(
                1,
                min(
                    self.rate_controller.current_concurrency_limit() if self.rate_controller else 4,
                    len(pending_chunks),
                ),
            )

            def _scan_chunk(chunk: ParsedChunk):
                if ctx.cancel_event is not None and ctx.cancel_event.is_set():
                    return chunk, [], False, "", True
                if ctx.pause_requested_fn():
                    pause_hit.set()
                    return chunk, [], False, "", True

                layout_checklist = ""
                if self.skill_provider is not None:
                    layout_checklist = self.skill_provider.get_layout_checklist(chunk.layout_type)
                sys_prompt = self._build_pass1_system_prompt(skills, allowed_causes, layout_checklist, chunk.layout_type)
                user_prompt = self._build_pass1_user_prompt(
                    parse_result.global_digest_text,
                    chunk,
                    sheet_full_context=sheet_context_map.get(chunk.sheet_name),
                )

                n_votes = self.vote_samples
                sample_temp = self.vote_temperature if n_votes > 1 else None
                round_lists: List[List[PointOutItem]] = []
                last_err = ""

                for v_idx in range(n_votes):
                    if ctx.cancel_event is not None and ctx.cancel_event.is_set():
                        return chunk, [], False, "", True
                    if ctx.pause_requested_fn():
                        pause_hit.set()
                        return chunk, [], False, "", True
                    try:
                        parsed, _ = self.llm_client.call_json_with_retry(
                            system_prompt=sys_prompt,
                            user_prompt=user_prompt,
                            label=f"SWRA:{chunk.chunk_id}:v{v_idx + 1}/{n_votes}",
                            thinking_enabled=ctx.thinking_enabled,
                            temperature=sample_temp,
                            expect_list=True,
                            schedule_mode=ctx.schedule_mode,
                            cancel_event=ctx.cancel_event,
                            response_schema=_SWRA_POINTS_JSON_SCHEMA,
                        )
                        round_lists.append(
                            self._convert_raw_items(parsed, allowed_causes, chunk.sheet_name, chunk.chunk_id, "pass1")
                        )
                    except WindowPausedInterrupt:
                        pause_hit.set()
                        return chunk, [], False, "", True
                    except LLMRetryExhaustedError as exc:
                        last_err = str(exc)
                        logger.warning("分片投票轮次失败 (%s v%d): %s", chunk.chunk_id, v_idx + 1, last_err)

                if not round_lists:
                    return chunk, [], True, last_err or "LLM调用全部失败", False

                eff_votes = len(round_lists)
                eff_min_keep = min(self.vote_min_keep, eff_votes)
                merged = aggregate_voted_points(round_lists, vote_samples=eff_votes, min_keep=eff_min_keep)
                return chunk, merged, False, "", False

            with ThreadPoolExecutor(max_workers=max_workers) as pool:
                fmap = {pool.submit(_scan_chunk, ch): ch for ch in pending_chunks}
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
                    with state_lock:
                        completed_steps += 1
                        if failed:
                            error_steps += 1
                            if err_msg:
                                last_fatal_error = err_msg
                        else:
                            succeeded_llm_steps += 1
                        cur_step = completed_steps
                        snap = _snapshot()
                    if failed and ctx.error_callback:
                        ctx.error_callback("SWRAドメイン統合", ch.label, err_msg, True)
                    if pts and ctx.points_callback and not self.enable_critic_pass:
                        ctx.points_callback(pts, "SWRAドメイン統合", ch.label)
                    if ctx.progress_callback:
                        ctx.progress_callback(cur_step, total_steps, "SWRAドメイン統合", ch.label, len(pts), snap)
                    pass1_points.extend(pts)

        if pause_hit.is_set():
            raise WindowPausedInterrupt("SWRA Pass-1 到达早间暂停时刻，已完成分片断点已落盘")

        # ---------- 阶段 3（开关）：宏观跨行一致性骨架专审 ----------
        cross_row_points: List[PointOutItem] = []
        if self.enable_cross_row_pass and parse_result.sheet_skeletons:
            done_cr: Dict[str, List[PointOutItem]] = {}
            if self.checkpoint_store is not None:
                done_cr = self.checkpoint_store.get_completed_chunks(ctx.review_id, ctx.file_index, "cross_row")

            for skel in parse_result.sheet_skeletons:
                if ctx.cancel_event is not None and ctx.cancel_event.is_set():
                    break
                if ctx.pause_requested_fn():
                    raise WindowPausedInterrupt("SWRA 跨行专审阶段到达早间暂停时刻，断点已落盘")

                skel_key = f"skeleton_{skel.sheet_name}"
                if skel_key in done_cr:
                    cached_cr = done_cr[skel_key]
                    cross_row_points.extend(cached_cr)
                    completed_steps += 1
                    succeeded_llm_steps += 1
                    if cached_cr and ctx.points_callback and not self.enable_critic_pass:
                        ctx.points_callback(cached_cr, "跨行整合性専審", skel.sheet_name)
                    if ctx.progress_callback:
                        ctx.progress_callback(completed_steps, total_steps, "跨行整合性専審", skel.sheet_name, len(cached_cr), _snapshot())
                    continue

                try:
                    parsed_cr, _ = self.llm_client.call_json_with_retry(
                        system_prompt=self._build_cross_row_system_prompt(allowed_causes),
                        user_prompt=self._build_cross_row_user_prompt(parse_result.global_digest_text, skel),
                        label=f"SWRA_CROSS_ROW:{skel.sheet_name}",
                        thinking_enabled=ctx.thinking_enabled,
                        expect_list=True,
                        schedule_mode=ctx.schedule_mode,
                        cancel_event=ctx.cancel_event,
                        response_schema=_SWRA_POINTS_JSON_SCHEMA,
                    )
                    cr_pts = self._convert_raw_items(parsed_cr, allowed_causes, skel.sheet_name, skel_key, "cross_row")
                    if self.checkpoint_store is not None:
                        self.checkpoint_store.upsert_chunk_result(
                            ctx.review_id, ctx.file_index, skel_key, "cross_row", "done", cr_pts
                        )
                    succeeded_llm_steps += 1
                    cross_row_points.extend(cr_pts)
                    if cr_pts and ctx.points_callback and not self.enable_critic_pass:
                        ctx.points_callback(cr_pts, "跨行整合性専審", skel.sheet_name)
                except WindowPausedInterrupt:
                    raise
                except LLMRetryExhaustedError as exc:
                    error_steps += 1
                    last_fatal_error = str(exc)
                    if self.checkpoint_store is not None:
                        self.checkpoint_store.upsert_chunk_result(
                            ctx.review_id, ctx.file_index, skel_key, "cross_row", "error", [], str(exc)
                        )
                    if ctx.error_callback:
                        ctx.error_callback("跨行整合性専審", skel.sheet_name, str(exc), True)

                completed_steps += 1
                if ctx.progress_callback:
                    ctx.progress_callback(completed_steps, total_steps, "跨行整合性専審", skel.sheet_name, len(cross_row_points), _snapshot())

        is_cancelled = bool(ctx.cancel_event is not None and ctx.cancel_event.is_set())
        if not is_cancelled and total_llm_units > 0 and succeeded_llm_steps == 0 and error_steps > 0:
            raise LLMRetryExhaustedError(
                f"文件 [{ctx.filename}] 全部 {error_steps}/{total_llm_units} 个 LLM 审查单元均调用失败，"
                f"已熔断阻止生成假零指摘报告: {last_fatal_error}"
            )

        llm_candidates = self._deduplicate_candidates(pass1_points + cross_row_points)

        # ---------- 阶段 4（开关）：Pass-2 Critic 反方工程师挑刺复核与去重合并 ----------
        if self.enable_critic_pass and llm_candidates:
            final_llm_points = self._run_critic_filter(
                candidates=llm_candidates,
                global_digest=parse_result.global_digest_text,
                chunk_text_map=chunk_text_map,
                skills=skills,
                ctx=ctx,
            )
            if final_llm_points and ctx.points_callback:
                ctx.points_callback(final_llm_points, "Critic最終精査", ctx.filename)
            return hard_points + final_llm_points

        return hard_points + llm_candidates

    @staticmethod
    def _resolve_allowed_causes(skills: List[DomainSkillPack]) -> List[str]:
        has_legacy = any(s.is_legacy_cause_skill for s in skills)
        if has_legacy:
            cats = []
            for s in skills:
                for c in s.allowed_causes:
                    if c not in cats:
                        cats.append(c)
            return cats or list(ALL_OFFICIAL_CAUSES)
        allowed: List[str] = []
        for s in skills:
            for c in s.allowed_causes:
                if c in SWRA_REVIEWABLE_CAUSES and c not in allowed:
                    allowed.append(c)
        return allowed or list(SWRA_REVIEWABLE_CAUSES)

    @staticmethod
    def _convert_raw_items(
        parsed,
        allowed_causes: List[str],
        sheet_name: str,
        chunk_id: str,
        pass_stage: str,
    ) -> List[PointOutItem]:
        raw_list = [parsed] if isinstance(parsed, dict) else (parsed if isinstance(parsed, list) else [])
        out: List[PointOutItem] = []
        for item in raw_list:
            if not isinstance(item, dict):
                continue
            desc = str(item.get("description", "")).strip()
            if not desc:
                continue
            loc = str(item.get("location", "不明")).strip() or "不明"
            if sheet_name and sheet_name not in loc:
                loc = f"{sheet_name} {loc}"
            out.append(
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category=normalize_swra_category(str(item.get("category", "")), allowed_causes),
                    severity=str(item.get("severity", "中")).strip() or "中",
                    location=loc,
                    description=desc,
                    suggestion=str(item.get("suggestion", "")).strip(),
                    status=ReviewStatus.pending,
                    confidence=1.0,
                    vote_count=1,
                    rule_ref=str(item.get("rule_ref") or "") or None,
                    source_chunk_id=chunk_id,
                    sheet_name=sheet_name,
                    pass_stage=pass_stage,
                )
            )
        return out

    @staticmethod
    def _deduplicate_candidates(points: List[PointOutItem]) -> List[PointOutItem]:
        """确定性初步去重：同一 Sheet + 同一/相邻行 + 描述高度相似时合并保留信息更全的一条。"""
        deduped: List[PointOutItem] = []
        for pt in points:
            pt_row = extract_primary_row(pt.location)
            merged = False
            for idx, existing in enumerate(deduped):
                if (existing.sheet_name or "") != (pt.sheet_name or ""):
                    continue
                ex_row = extract_primary_row(existing.location)
                same_pos = (
                    (pt_row is not None and ex_row is not None and abs(pt_row - ex_row) <= 1)
                    or (pt.location.strip() == existing.location.strip())
                )
                if same_pos and _bigram_similarity(existing.description, pt.description) >= 0.45:
                    if len(pt.description) > len(existing.description):
                        pt.vote_count = max(pt.vote_count, existing.vote_count)
                        pt.confidence = max(pt.confidence, existing.confidence)
                        deduped[idx] = pt
                    merged = True
                    break
            if not merged:
                deduped.append(pt)
        return deduped

    def _run_critic_filter(
        self,
        candidates: List[PointOutItem],
        global_digest: str,
        chunk_text_map: Dict[str, str],
        skills: List[DomainSkillPack],
        ctx: PipelineExecutionContext,
    ) -> List[PointOutItem]:
        """Pass-2 反方工程师挑刺复核：尝试用全书摘要与反例反驳每条候选指摘，过滤评分 < CRITIC_MIN_SCORE 的误报。"""
        neg_lines: List[str] = []
        seen_neg_keys: Set[Tuple[str, str]] = set()
        for sk in skills:
            for ex in sk.negative_examples[:5]:
                nk = (str(ex.get("description", "")).strip(), str(ex.get("reject_reason", "")).strip())
                if nk in seen_neg_keys or not nk[0]:
                    continue
                seen_neg_keys.add(nk)
                neg_lines.append(f"- 過去誤指摘: {nk[0]} / 却下理由: {nk[1]}")
        neg_block = "\n".join(neg_lines) if neg_lines else "（登録済み誤指摘反例なし）"

        sys_prompt = (
            "あなたは厳格なシニアソフトウェア開発者（反証レビュアー / Critic）です。\n"
            "AIが抽出した候補指摘リストを受け取り、誤指摘（他シートで定義済み、取消線<del>部分への指摘、過度な難癖、重複指摘）を厳しく棄却してください。\n"
            "各候補について 1〜5 の確信度スコアを付け、JSON配列のみで返却すること：\n"
            '[{"index": 0, "score": 1〜5, "duplicate_of": nullまたは重複先index, "reason": "判定理由"}]\n'
            "基準: 5=明確な欠陥, 4=有効な指摘, 3=曖昧/参考レベル, 1〜2=誤指摘・重複。"
        )

        kept: List[PointOutItem] = []
        batch_size = 10
        for start in range(0, len(candidates), batch_size):
            batch = candidates[start : start + batch_size]
            payload_items = []
            for local_idx, pt in enumerate(batch):
                ctx_snip = (chunk_text_map.get(pt.source_chunk_id or "", "") or "")[:1200]
                payload_items.append(
                    {
                        "index": local_idx,
                        "category": pt.category,
                        "location": pt.location,
                        "description": pt.description,
                        "suggestion": pt.suggestion,
                        "source_excerpt": ctx_snip,
                    }
                )
            user_prompt = (
                f"【全書グローバル概要】:\n{global_digest}\n\n"
                f"【過去の誤指摘反例（これに該当するものはscore<=2で棄却）】:\n{neg_block}\n\n"
                f"【精査対象の候補指摘リスト】:\n{json.dumps(payload_items, ensure_ascii=False, indent=2)}\n\n"
                "JSON配列のみを出力してください："
            )
            try:
                parsed, _ = self.llm_client.call_json_with_retry(
                    system_prompt=sys_prompt,
                    user_prompt=user_prompt,
                    label=f"SWRA_CRITIC:{ctx.filename}:{start}",
                    thinking_enabled=ctx.thinking_enabled,
                    expect_list=True,
                    schedule_mode=ctx.schedule_mode,
                    cancel_event=ctx.cancel_event,
                    response_schema=_SWRA_CRITIC_JSON_SCHEMA,
                )
                verdicts = parsed if isinstance(parsed, list) else []
                verdict_by_idx = {
                    int(v["index"]): v for v in verdicts if isinstance(v, dict) and "index" in v
                }
                for local_idx, pt in enumerate(batch):
                    v = verdict_by_idx.get(local_idx)
                    if v is None:
                        kept.append(pt)
                        continue
                    score = int(v.get("score", 4))
                    dup_of = v.get("duplicate_of")
                    if dup_of is not None and isinstance(dup_of, int) and dup_of != local_idx:
                        continue
                    if score >= self.critic_min_score:
                        updated = pt.model_copy(deep=True)
                        updated.pass_stage = "critic_kept"
                        updated.confidence = round(min(1.0, max(updated.confidence, score / 5.0)), 2)
                        kept.append(updated)
            except WindowPausedInterrupt:
                raise
            except LLMRetryExhaustedError as exc:
                logger.warning("Critic 复核失败，回退保留当前批次候选指摘: %s", exc)
                kept.extend(batch)
        return kept

    @staticmethod
    def _build_pass1_system_prompt(
        skills: List[DomainSkillPack],
        allowed_causes: List[str],
        layout_checklist: str,
        layout_type: BlockLayoutType,
    ) -> str:
        cat_list = "\n".join(f"- {c}" for c in allowed_causes)
        skill_blocks: List[str] = []
        neg_blocks: List[str] = []
        seen_neg_keys: Set[Tuple[str, str]] = set()
        for sk in skills:
            skill_blocks.append(f"### ドメインスキル: {sk.display_name} ({sk.domain_id})\n{sk.skill_markdown}")
            for ex in sk.negative_examples[:5]:
                nk = (str(ex.get("description", "")).strip(), str(ex.get("reject_reason", "")).strip())
                if nk in seen_neg_keys or not nk[0]:
                    continue
                seen_neg_keys.add(nk)
                neg_blocks.append(
                    f"- 誤指摘事例: {nk[0]} → 却下理由: {nk[1]}"
                )

        layout_section = f"\n\n{layout_checklist}" if layout_checklist else ""
        neg_section = (
            "\n\n## 【現場フィードバック済み誤指摘反例（同種ケースは指摘しないこと）】\n" + "\n".join(neg_blocks)
            if neg_blocks
            else ""
        )
        meta_note = (
            "\n※ 対象ブロックは表紙・改訂履歴（revision_or_meta）です。明白な未確定TBDや整合矛盾以外は指摘しないでください。"
            if layout_type == BlockLayoutType.revision_or_meta
            else ""
        )

        return (
            "あなたは車載・産業用組込みソフトウェアの経験豊富な品質保証エンジニアです。\n"
            "提供された SWRA 帳票ブロック（正確なセル座標付き HTML）を以下のドメイン知識と版式チェックリストに基づきレビューしてください。\n\n"
            f"【出力可能な原因区分カテゴリ一覧】（categoryには必ずこの中から完全一致で選択）:\n{cat_list}\n\n"
            + "\n\n".join(skill_blocks)
            + layout_section
            + neg_section
            + meta_note
            + "\n\n【出力形式】:\n"
            "問題がない場合は必ず [] を出力すること。JSON配列のみ出力し説明文は書かないこと。\n"
            '[{"category":"原因区分一覧から選択","severity":"高/中/低","location":"シート名 行XX (セル座標)","description":"具体的問題点","suggestion":"具体的な修正提案","rule_ref":"該当ルールID"}]'
        )

    def _build_sheet_full_context_map(self, chunks: List[ParsedChunk]) -> Dict[str, str]:
        """按 Sheet 聚合完整 HTML 上下文前缀（供 256K 升级档或 ENABLE_FULL_SHEET_CONTEXT 开关命中 vLLM Prefix Cache）。"""
        profile = getattr(self.llm_client, "profile", None)
        chunk_budget = int(getattr(profile, "chunk_max_chars", 150000) or 150000)
        max_sheet_chars = max(12000, int(chunk_budget * 0.75))

        by_sheet: Dict[str, List[str]] = {}
        for ch in chunks:
            by_sheet.setdefault(ch.sheet_name, []).append(
                f"<!-- Block: {ch.chunk_id} (Rows {ch.excel_row_start}~{ch.excel_row_end}) -->\n{ch.text_content}"
            )

        out: Dict[str, str] = {}
        for sheet_name, parts in by_sheet.items():
            if len(parts) <= 1:
                continue
            joined = "\n\n".join(parts)
            if len(joined) > max_sheet_chars:
                joined = joined[:max_sheet_chars] + "\n<!-- ...シート後半省略（上限到達）... -->"
            out[sheet_name] = joined
        return out

    @staticmethod
    def _build_pass1_user_prompt(
        global_digest: str,
        chunk: ParsedChunk,
        sheet_full_context: Optional[str] = None,
    ) -> str:
        sheet_prefix_block = (
            f"【同シート「{chunk.sheet_name}」全体コンテキスト（Prefix Cache共有・他ブロック定義参照用）】:\n"
            f"{sheet_full_context}\n\n"
            if sheet_full_context
            else ""
        )
        return (
            "以下は帳票全体の参照インデックス（他シート定義済みの誤指摘防止用）と、今回レビュー対象のブロックです。\n\n"
            f"【全書グローバル参照インデックス】:\n{global_digest}\n\n"
            f"{sheet_prefix_block}"
            f"【レビュー対象ブロック】:\n{chunk.text_content}\n\n"
            "上記レビュー対象ブロックに対する指摘のみをJSON配列で出力してください："
        )

    @staticmethod
    def _build_cross_row_system_prompt(allowed_causes: List[str]) -> str:
        cat_list = "\n".join(f"- {c}" for c in allowed_causes)
        return (
            "あなたは組込みSWRAの行間整合性・網羅性専門レビュアーです。\n"
            "細かい語句の誤記ではなく、複数行を横断して初めて見つかる構造的欠陥のみを指摘してください：\n"
            "1. 正常系要件に対して対応する異常系・フェールセーフ・解除条件が欠落している\n"
            "2. 異なる行の間で同一信号の周期・タイムアウト・閾値・初期値が矛盾している\n"
            "3. 状態遷移や条件分岐において条件の重複・隙間・未定義状態への遷移がある\n\n"
            f"【使用可能なcategory】:\n{cat_list}\n"
            "問題がなければ [] を出力。JSON配列のみ出力すること。\n"
            '[{"category":"...","severity":"高/中/低","location":"シート名 行XX〜行YY","description":"行間の矛盾・欠落の詳細","suggestion":"修正案","rule_ref":"CROSS_ROW"}]'
        )

    @staticmethod
    def _build_cross_row_user_prompt(global_digest: str, skeleton: SheetSkeleton) -> str:
        return (
            f"【全書インデックス】:\n{global_digest}\n\n"
            f"【シート「{skeleton.sheet_name}」行間比較用コンパクト骨格表（全{skeleton.row_count}行）】:\n"
            f"{skeleton.skeleton_html}\n\n"
            "複数行横断の矛盾・欠落のみをJSON配列で出力してください："
        )
