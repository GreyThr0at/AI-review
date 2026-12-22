#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""T05 验收测试：插件注册中心与夜间时间窗 / 16↔4 冷却 600s 自适应并发限流器。"""

from datetime import datetime

import pytest

from backend.config import CST, MODEL_PROFILES
from backend.contracts import (
    BlockLayoutType,
    DocumentParseResult,
    DocumentStage,
    DomainSkillPack,
    ExportArtifactPaths,
    PipelineExecutionContext,
    PointOutItem,
)
from backend.core.rate_controller import RateController
from backend.core.registry import PluginRegistry
from backend.exceptions import WindowPausedInterrupt


class _DummyParser:
    stage = DocumentStage.swra

    def can_handle(self, filename: str, file_path: str) -> bool:
        return filename.endswith(".xlsx")

    def parse(self, file_path, filename, chunk_max_chars, options=None):
        return DocumentParseResult(source_file=filename, stage=self.stage, global_digest_text="", chunks=[])


class _DummySkillProvider:
    def list_available_domains(self):
        return []

    def match_domains_by_filename(self, filename: str):
        return ["common_base"]

    def load_domain_packs(self, domain_ids):
        return []

    def get_layout_checklist(self, layout_type: BlockLayoutType) -> str:
        return ""


class _DummyPipeline:
    stage = DocumentStage.swra

    def calculate_total_steps(self, parse_result, skills) -> int:
        return len(parse_result.chunks)

    def execute(self, parse_result, skills, ctx: PipelineExecutionContext):
        return []


class _DummyExporter:
    def export(self, points, source_filename, review_date, output_dir, generate_chinese=True):
        return ExportArtifactPaths(jp_excel_path="a.xlsx", jp_excel_filename="a.xlsx")


def test_plugin_registry_resolves_all_four_slots():
    reg = PluginRegistry()
    reg.register_parser(_DummyParser())
    reg.set_skill_provider(_DummySkillProvider())
    reg.register_pipeline(_DummyPipeline())
    reg.set_exporter(_DummyExporter())

    assert reg.resolve_parser("test_SWRA.xlsx").stage == DocumentStage.swra
    assert reg.get_pipeline(DocumentStage.swra).stage == DocumentStage.swra
    assert reg.get_skill_provider().match_domains_by_filename("x.xlsx") == ["common_base"]
    assert reg.get_exporter().export([], "x.xlsx", datetime.now(CST), ".").jp_excel_filename == "a.xlsx"


def test_rate_controller_night_16_to_4_cooldown_600s_and_morning_pause():
    profile = MODEL_PROFILES["qwen3_35b_a3b_64k"]
    fake_now = [datetime(2026, 12, 22, 23, 30, 0, tzinfo=CST)]
    fake_mono = [1000.0]

    rc = RateController(
        profile=profile,
        night_start_hhmm="22:00",
        night_end_hhmm="08:00",
        clock_fn=lambda: fake_now[0],
        monotonic_fn=lambda: fake_mono[0],
    )

    # 1. 夜间 23:30 窗口内初始并发上限为 16
    assert rc.is_within_night_window() is True
    assert rc.current_concurrency_limit() == 16
    rc.check_or_pause("night_window")  # 不应抛异常

    # 2. 上报低吐字速率（低于 baseline 25.0 * 0.45 = 11.25）触发降级至 4
    degraded = rc.report_metrics(tokens_per_sec=6.0, completion_tokens=120, is_error_or_429=False)
    assert degraded is True
    assert rc.current_concurrency_limit() == 4

    # 599 秒时仍处于冷却期
    fake_mono[0] = 1599.0
    assert rc.current_concurrency_limit() == 4

    # 600 秒后自动恢复至 16
    fake_mono[0] = 1600.0
    assert rc.current_concurrency_limit() == 16

    # HTTP 429 错误同样立即降级至 4
    assert rc.report_metrics(is_error_or_429=True) is True
    assert rc.current_concurrency_limit() == 4

    # 3. 到达早间 08:01 时，night_window 模式触发 WindowPausedInterrupt 优雅挂起
    fake_now[0] = datetime(2026, 12, 23, 8, 1, 0, tzinfo=CST)
    assert rc.is_within_night_window() is False
    assert rc.current_concurrency_limit() == 4  # 白天并发上限为 4
    with pytest.raises(WindowPausedInterrupt):
        rc.check_or_pause("night_window")
    # immediate 模式白天仍允许执行
    rc.check_or_pause("immediate")
