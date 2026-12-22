#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""T14 验收测试：SWRA 多阶段流水线（N=5 投票归桶置信度分级、Pass-2 Critic 开关、SQLite 分片断点跳过）。"""

import threading
from typing import Any, List, Tuple

from backend.contracts import (
    BlockLayoutType,
    DocumentParseResult,
    DocumentStage,
    DomainSkillPack,
    LLMCallResult,
    ParsedChunk,
    PipelineExecutionContext,
    ReviewPipelineProtocol,
    SheetSkeleton,
)
from backend.core.checkpoint_store import CheckpointStore
from backend.plugins.pipelines.swra_pipeline import SWRAReviewPipeline


class _ScriptedMockLLMClient:
    """按预设剧本响应的离线 Mock LLMClient，记录实际调用次数。"""

    def __init__(self, responses: List[Any]):
        self._responses = list(responses)
        self.calls: List[str] = []

    def call_json_with_retry(self, system_prompt, user_prompt, label="", **kwargs) -> Tuple[Any, LLMCallResult]:
        self.calls.append(label)
        payload = self._responses.pop(0) if self._responses else []
        return payload, LLMCallResult(
            content="[]",
            prompt_tokens=100,
            completion_tokens=50,
            elapsed_seconds=0.5,
            tokens_per_second=100.0,
        )


def _sample_parse_result() -> DocumentParseResult:
    chunk = ParsedChunk(
        chunk_id="swra_s1_b1",
        label="test.xlsx - S1 (Block 1)",
        source_file="test.xlsx",
        sheet_name="S1",
        stage=DocumentStage.swra,
        layout_type=BlockLayoutType.condition_action_table,
        text_content='<table><tr r="10"><td c="B10">REQ-1</td><td c="C10">タイムアウト処理</td></tr></table>',
        excel_row_start=10,
        excel_row_end=20,
    )
    return DocumentParseResult(
        source_file="test.xlsx",
        stage=DocumentStage.swra,
        global_digest_text="【表示シート一覧】: S1",
        chunks=[chunk],
        sheet_skeletons=[
            SheetSkeleton(sheet_name="S1", row_count=16, skeleton_html='<table><tr r="10"><td>REQ-1</td></tr></table>')
        ],
    )


def _sample_skill() -> DomainSkillPack:
    return DomainSkillPack(
        domain_id="common_base",
        display_name="共通基礎",
        description="base",
        keywords=[],
        allowed_causes=[
            "内容確認・Contents Confirmation",
            "要件定義の不備・Inadequate Requirement Definition",
            "記述ミス・Miswriting",
        ],
        skill_markdown="テストルール",
    )


def _make_ctx(review_id: str = "rev-t14") -> PipelineExecutionContext:
    return PipelineExecutionContext(
        review_id=review_id,
        file_index=0,
        filename="test.xlsx",
        thinking_enabled=False,
        schedule_mode="immediate",
        cancel_event=threading.Event(),
        pause_requested_fn=lambda: False,
    )


def test_vote_samples_5_bucketing_confidence_and_filtering(temp_db):
    # 5 轮采样：
    # - 行10 出现 4 次（不同措辞但同坐标同分类） -> 保留，vote_count=4, confidence=0.8
    # - 行15 出现 2 次（不同措辞同坐标）         -> 保留，vote_count=2, confidence=0.4，带【要確認・低確信(2/5)】前缀
    # - 行20 仅出现 1 次（单次随机幻觉）         -> 丢弃！
    r1 = [
        {"category": "要件定義の不備・Inadequate Requirement Definition", "severity": "高", "location": "S1 行10 (C10)", "description": "タイムアウト時間が未定義です", "suggestion": "ms値を明記"},
        {"category": "内容確認・Contents Confirmation", "severity": "中", "location": "S1 行15 (D15)", "description": "初期値が不明確です", "suggestion": "初期値を記載"},
        {"category": "記述ミス・Miswriting", "severity": "低", "location": "S1 行20 (E20)", "description": "単発の誤幻覚指摘", "suggestion": "不要"},
    ]
    r2 = [
        {"category": "要件定義の不備・Inadequate Requirement Definition", "severity": "高", "location": "S1 行10 (C10)", "description": "タイムアウト確定時間の記載がありません（許容誤差も欠落）", "suggestion": "具体的なms値と許容誤差を追記"},
    ]
    r3 = [
        {"category": "要件定義の不備・Inadequate Requirement Definition", "severity": "高", "location": "S1 行10", "description": "タイムアウト時間未記載", "suggestion": "修正"},
        {"category": "内容確認・Contents Confirmation", "severity": "中", "location": "S1 行15", "description": "電源ON時の初期値記載なし", "suggestion": "0等の初期値を明記してください"},
    ]
    r4 = [
        {"category": "要件定義の不備・Inadequate Requirement Definition", "severity": "高", "location": "S1 行10 (C10)", "description": "タイムアウト時間欠落", "suggestion": "追記"},
    ]
    r5 = []

    mock_llm = _ScriptedMockLLMClient([r1, r2, r3, r4, r5])
    cp = CheckpointStore(temp_db)
    cp.upsert_task("rev-vote", "R1", "running", "immediate", False, {})

    pipe = SWRAReviewPipeline(
        llm_client=mock_llm,
        checkpoint_store=cp,
        enable_cross_row_pass=False,
        enable_critic_pass=False,
        vote_samples=5,
        vote_min_keep=2,
    )
    assert isinstance(pipe, ReviewPipelineProtocol)

    pts = pipe.execute(_sample_parse_result(), [_sample_skill()], _make_ctx("rev-vote"))
    assert len(mock_llm.calls) == 5
    assert len(pts) == 2

    by_votes = {p.vote_count: p for p in pts}
    assert 4 in by_votes
    assert by_votes[4].confidence == 0.8
    assert "許容誤差" in by_votes[4].description  # 取最详尽表述

    assert 2 in by_votes
    assert by_votes[2].confidence == 0.4
    assert by_votes[2].description.startswith("【要確認・低確信(2/5)】")

    # 验证断点跳过：用同一 review_id 再次执行，不再调用 LLM！
    mock_llm_2 = _ScriptedMockLLMClient([])
    pipe2 = SWRAReviewPipeline(
        llm_client=mock_llm_2,
        checkpoint_store=cp,
        enable_cross_row_pass=False,
        enable_critic_pass=False,
        vote_samples=5,
    )
    pts_resumed = pipe2.execute(_sample_parse_result(), [_sample_skill()], _make_ctx("rev-vote"))
    assert len(mock_llm_2.calls) == 0
    assert len(pts_resumed) == 2


def test_critic_pass_filters_low_score_and_merges_duplicates(temp_db):
    pass1_resp = [
        {"category": "要件定義の不備・Inadequate Requirement Definition", "severity": "高", "location": "S1 行10", "description": "真の欠陥指摘A", "suggestion": "修正A"},
        {"category": "内容確認・Contents Confirmation", "severity": "低", "location": "S1 行12", "description": "他シート定義済みの誤指摘B", "suggestion": "修正B"},
    ]
    critic_resp = [
        {"index": 0, "score": 5, "duplicate_of": None, "reason": "有効な欠陥"},
        {"index": 1, "score": 2, "duplicate_of": None, "reason": "他シートで定義済みのため誤指摘"},
    ]
    mock_llm = _ScriptedMockLLMClient([pass1_resp, critic_resp])
    pipe = SWRAReviewPipeline(
        llm_client=mock_llm,
        enable_cross_row_pass=False,
        enable_critic_pass=True,
        vote_samples=1,
        critic_min_score=4,
    )
    pts = pipe.execute(_sample_parse_result(), [_sample_skill()], _make_ctx("rev-critic"))
    assert len(pts) == 1
    assert pts[0].pass_stage == "critic_kept"
    assert "真の欠陥指摘A" in pts[0].description


def test_pipeline_circuit_breaker_on_100_percent_llm_failure_and_full_sheet_switch():
    import pytest
    from backend.exceptions import LLMRetryExhaustedError

    # 1. 验证 100% LLM 单元失败时触发熔断抛出 LLMRetryExhaustedError，绝不伪造 0 指摘成功结果
    class _AlwaysFailLLM:
        def call_json_with_retry(self, *args, **kwargs):
            raise LLMRetryExhaustedError("vLLM 连接超时")

    fail_pipe = SWRAReviewPipeline(
        llm_client=_AlwaysFailLLM(),
        enable_cross_row_pass=True,
        enable_critic_pass=False,
        vote_samples=1,
    )
    errors_reported = []
    ctx = _make_ctx("rev-all-fail")
    ctx.error_callback = lambda sk, ch, msg, is_err: errors_reported.append((sk, ch, msg, is_err))
    with pytest.raises(LLMRetryExhaustedError):
        fail_pipe.execute(_sample_parse_result(), [_sample_skill()], ctx)
    assert len(errors_reported) == 2  # 1 pass1 chunk + 1 cross_row skeleton

    # 2. 验证升级档开关 enable_full_sheet_context=True 在多块同 Sheet 下注入统一共享前缀
    captured_prompts: List[str] = []

    class _CapturePromptLLM:
        def call_json_with_retry(self, system_prompt, user_prompt, label="", **kwargs):
            captured_prompts.append(user_prompt)
            return [], LLMCallResult("[]", 120, 10, 0.1, 100.0)

    c1 = ParsedChunk(
        chunk_id="s1_b1",
        label="S1 B1",
        source_file="t.xlsx",
        sheet_name="S1",
        stage=DocumentStage.swra,
        layout_type=BlockLayoutType.condition_action_table,
        text_content='<table><tr r="5"><td c="B5">SWR-1</td><td c="C5">定義A</td></tr></table>',
        excel_row_start=5,
        excel_row_end=5,
    )
    c2 = ParsedChunk(
        chunk_id="s1_b2",
        label="S1 B2",
        source_file="t.xlsx",
        sheet_name="S1",
        stage=DocumentStage.swra,
        layout_type=BlockLayoutType.condition_action_table,
        text_content='<table><tr r="20"><td c="B20">SWR-2</td><td c="C20">定義B</td></tr></table>',
        excel_row_start=20,
        excel_row_end=20,
    )
    multi_pr = DocumentParseResult(
        source_file="t.xlsx",
        stage=DocumentStage.swra,
        global_digest_text="概要",
        chunks=[c1, c2],
    )
    fs_pipe = SWRAReviewPipeline(
        llm_client=_CapturePromptLLM(),
        enable_cross_row_pass=False,
        enable_critic_pass=False,
        enable_full_sheet_context=True,
    )
    fs_pipe.execute(multi_pr, [_sample_skill()], _make_ctx("rev-fs"))
    assert len(captured_prompts) == 2
    prefix_0 = captured_prompts[0].split("【レビュー対象ブロック】:")[0]
    prefix_1 = captured_prompts[1].split("【レビュー対象ブロック】:")[0]
    assert "Prefix Cache共有" in prefix_0
    assert prefix_0 == prefix_1
