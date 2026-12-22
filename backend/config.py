#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全局配置、模型配置档 (ModelProfile)、分阶段汇报隐藏开关与夜间时间窗参数。
严格遵循 docs/DESIGN.md 第 2.1 节契约定义。
"""

import os
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from typing import Dict, Literal

# ================= 东八区时间戳 =================
CST = timezone(timedelta(hours=8), "Asia/Shanghai")


def now_cst() -> datetime:
    """返回东八区 (Asia/Shanghai) 当前时间。"""
    return datetime.now(CST)


# ================= 项目物理路径契约 =================
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BACKEND_DIR = os.path.join(PROJECT_ROOT, "backend")
FRONTEND_DIR = os.path.join(PROJECT_ROOT, "frontend")

# 临时缓存目录（仅此两处允许被 cleanup_manager.py 清理）
UPLOAD_DIR = os.path.join(PROJECT_ROOT, "uploads")
REVIEW_SKILLS_DIR = os.path.join(PROJECT_ROOT, "review_skills")

# 永久核心资产目录（物理免疫清理）
DOMAIN_SKILLS_DIR = os.path.join(PROJECT_ROOT, "domain_skills")
LAYOUT_CHECKLISTS_DIR = os.path.join(PROJECT_ROOT, "layout_checklists")
STORAGE_DIR = os.path.join(PROJECT_ROOT, "storage")
DB_PATH = os.path.join(STORAGE_DIR, "aireview.db")

# 官方 L5 报告模板路径（可选；缺失时由导出器自动降级生成同结构 Excel）
RECORD_TEMPLATE_PATH = os.path.join(PROJECT_ROOT, "【管理L5】_AIReviewRecord.xlsx")

# ================= 服务与清理基础常量 =================
SERVER_PORT: int = int(os.getenv("AIREVIEW_SERVER_PORT", "8890"))
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm", ".csv", ".tsv"}
LOG_ARCHIVE_EXTENSIONS = {".zip", ".7z"}
THINKING_ENABLED: bool = os.getenv("AIREVIEW_THINKING_ENABLED", "true").lower() in ("1", "true", "yes")
CLEANUP_MAX_AGE_DAYS: int = int(os.getenv("AIREVIEW_CLEANUP_MAX_AGE_DAYS", "30"))
CLEANUP_INTERVAL_HOURS: int = int(os.getenv("AIREVIEW_CLEANUP_INTERVAL_HOURS", "24"))

# ================= 类型别名 =================
ThinkingControlMode = Literal["qwen3_dual", "openai_reasoning", "disabled"]
JsonOutputMode = Literal["prompt_extract", "json_schema"]
ContextStrategy = Literal["chunked_with_digest", "full_sheet_prefix_cache"]
ScheduleMode = Literal["immediate", "night_window"]


def _env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None:
        return default
    return raw.strip().lower() in ("1", "true", "yes", "on")


def _env_int(name: str, default: int) -> int:
    raw = os.getenv(name)
    if raw is None:
        return default
    try:
        return int(raw.strip())
    except ValueError:
        return default


def _env_float(name: str, default: float) -> float:
    raw = os.getenv(name)
    if raw is None:
        return default
    try:
        return float(raw.strip())
    except ValueError:
        return default


@dataclass(frozen=True)
class ModelProfile:
    """模型能力与限流配置档：切换模型仅需更改 ACTIVE_MODEL_PROFILE。"""

    profile_id: str
    api_base_url: str
    api_key: str
    model_name: str
    context_window_tokens: int
    chunk_max_chars: int
    max_output_tokens: int
    temperature: float
    thinking_mode: ThinkingControlMode
    json_mode: JsonOutputMode
    context_strategy: ContextStrategy
    day_concurrency: int
    night_max_concurrency: int
    degraded_concurrency: int
    cooldown_seconds: int
    baseline_tokens_per_sec: float
    degrade_tps_ratio: float
    request_timeout_seconds: int


MODEL_PROFILES: Dict[str, ModelProfile] = {
    # 当前现网默认档：64K共享vLLM实例 (Qwen3.6-35B-A3B-FP8)
    "qwen3_35b_a3b_64k": ModelProfile(
        profile_id="qwen3_35b_a3b_64k",
        api_base_url=os.getenv("AIREVIEW_API_BASE_URL", "http://10.194.146.71:8000/v1"),
        api_key=os.getenv("AIREVIEW_API_KEY", "not-needed"),
        model_name=os.getenv("AIREVIEW_MODEL_NAME", "/home/ubuntu/data/Qwen3___6-35B-A3B-FP8"),
        context_window_tokens=65536,
        chunk_max_chars=36000,
        max_output_tokens=16384,
        temperature=0.2,
        thinking_mode="qwen3_dual",
        json_mode="prompt_extract",
        context_strategy="chunked_with_digest",
        day_concurrency=4,
        night_max_concurrency=16,
        degraded_concurrency=4,
        cooldown_seconds=600,
        baseline_tokens_per_sec=25.0,
        degrade_tps_ratio=0.45,
        request_timeout_seconds=300,
    ),
    # 未来升级预置档：Qwen4 / 100B级 256K长上下文实例（改一行ACTIVE_MODEL_PROFILE即切换）
    "qwen4_100b_256k": ModelProfile(
        profile_id="qwen4_100b_256k",
        api_base_url=os.getenv("AIREVIEW_QWEN4_API_BASE_URL", "http://10.194.146.71:8000/v1"),
        api_key=os.getenv("AIREVIEW_QWEN4_API_KEY", "not-needed"),
        model_name=os.getenv("AIREVIEW_QWEN4_MODEL_NAME", "/home/ubuntu/data/Qwen4-100B-FP8"),
        context_window_tokens=262144,
        chunk_max_chars=150000,
        max_output_tokens=32768,
        temperature=0.2,
        thinking_mode="qwen3_dual",
        json_mode="json_schema",
        context_strategy="full_sheet_prefix_cache",
        day_concurrency=4,
        night_max_concurrency=12,
        degraded_concurrency=4,
        cooldown_seconds=600,
        baseline_tokens_per_sec=18.0,
        degrade_tps_ratio=0.45,
        request_timeout_seconds=420,
    ),
}

# 唯一激活的模型档位标识（环境变量 AIREVIEW_MODEL_PROFILE 可覆盖）
ACTIVE_MODEL_PROFILE: str = os.getenv("AIREVIEW_MODEL_PROFILE", "qwen3_35b_a3b_64k")


def get_active_model_profile(profile_id: str | None = None) -> ModelProfile:
    """获取当前激活的 ModelProfile。"""
    key = profile_id or ACTIVE_MODEL_PROFILE
    if key not in MODEL_PROFILES:
        raise KeyError(f"未知的 ModelProfile: {key}，可选值: {list(MODEL_PROFILES.keys())}")
    return MODEL_PROFILES[key]


# ================= 隐藏汇报特性开关（前端严禁渲染，供后台分批次解锁汇报） =================
# 开关1：是否启用长表「抽骨架」宏观跨行一致性专审 Pass
ENABLE_CROSS_ROW_PASS: bool = _env_bool("AIREVIEW_ENABLE_CROSS_ROW_PASS", True)
# 开关2：自洽性多次采样投票次数（1=单次扫描基线；设为5时自动启用N=5多轮投票抗随机幻觉与票数置信度分级）
VOTE_SAMPLES: int = max(1, _env_int("AIREVIEW_VOTE_SAMPLES", 1))
# 当 VOTE_SAMPLES > 1 时自动切换的采样温度（避免低温下5次输出趋同失去投票去噪作用）
VOTE_TEMPERATURE: float = _env_float("AIREVIEW_VOTE_TEMPERATURE", 0.6)
# 投票保留最低票数阈值（例如5次采样中仅出现1次的孤立随机幻觉直接丢弃，>=2票保留并分级）
VOTE_MIN_KEEP: int = max(1, _env_int("AIREVIEW_VOTE_MIN_KEEP", 2))
# 开关3：是否启用 Pass-2 Critic 反方工程师挑刺复核与跨规则去重合并（消除5票全错的系统性误报）
ENABLE_CRITIC_PASS: bool = _env_bool("AIREVIEW_ENABLE_CRITIC_PASS", False)
# Critic 保留阈值（1~5分，仅保留 >= CRITIC_MIN_SCORE 的指摘）
CRITIC_MIN_SCORE: int = _env_int("AIREVIEW_CRITIC_MIN_SCORE", 4)

# ================= 升级档能力演进开关（前端严禁渲染，支持独立开启或随 qwen4_100b_256k 档位自动激活） =================
# 开关4：是否开启同 Sheet 全表上下文共享前缀（命中 vLLM Prefix Cache 并消除同表跨块误报）
ENABLE_FULL_SHEET_CONTEXT: bool = _env_bool("AIREVIEW_ENABLE_FULL_SHEET_CONTEXT", False)
# 开关5：是否开启 OpenAI/vLLM 结构化 json_schema 强约束解码（服务端不支持时自动无感降级）
ENABLE_JSON_SCHEMA_OUTPUT: bool = _env_bool("AIREVIEW_ENABLE_JSON_SCHEMA", False)
# 开关6：是否强制切换为 OpenAI reasoning_effort 推理控制模式（适配 o1/o3/新一代兼容推理端点）
ENABLE_OPENAI_REASONING: bool = _env_bool("AIREVIEW_ENABLE_OPENAI_REASONING", False)
OPENAI_REASONING_EFFORT: str = os.getenv("AIREVIEW_REASONING_EFFORT", "medium").strip() or "medium"

# ================= 夜间批处理时间窗配置（东八区 CST） =================
DEFAULT_SCHEDULE_MODE: ScheduleMode = (
    "night_window"
    if os.getenv("AIREVIEW_DEFAULT_SCHEDULE_MODE", "immediate") == "night_window"
    else "immediate"
)
NIGHT_WINDOW_START_HHMM: str = os.getenv("AIREVIEW_NIGHT_WINDOW_START", "22:00")
NIGHT_WINDOW_END_HHMM: str = os.getenv("AIREVIEW_NIGHT_WINDOW_END", "08:00")
