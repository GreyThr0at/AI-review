#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全局唯一契约真源：全部核心枚举、Pydantic 数据模型、Dataclass 与四大插件 Protocol 定义。
严格遵循 docs/DESIGN.md 第 2.2 节契约，严禁下游任务私自更改字段名与签名。
"""

from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum
from typing import Any, Callable, Dict, List, Optional, Protocol, Tuple, runtime_checkable

from pydantic import BaseModel, Field

from backend.config import now_cst


class DocumentStage(str, Enum):
    """账票所属研发阶段标识。"""

    swra = "swra"
    swi = "swi"


class BlockLayoutType(str, Enum):
    """解析器识别出的子表版式原型。"""

    state_matrix = "state_matrix"
    io_signal_table = "io_signal_table"
    condition_action_table = "condition_action_table"
    prose_specification = "prose_specification"
    diagram_heavy = "diagram_heavy"
    revision_or_meta = "revision_or_meta"


class ReviewStatus(str, Enum):
    """指摘处置状态（与 V1 前端枚举值严格一致）。"""

    pending = "未対応"
    completed = "対応完了"
    unnecessary = "修正不要"
    incorrect = "誤指摘"


class TaskLifecycleStatus(str, Enum):
    """后台审查任务全生命周期状态。"""

    pending = "pending"
    waiting_skills = "waiting_skills"
    scheduled_night = "scheduled_night"
    running = "running"
    paused_window = "paused_window"
    completed = "completed"
    error = "error"
    cancelled = "cancelled"


# 官方【管理L5】模板允许的 5 大原因区分（前 3 项为单份 SWRA 可审项，后 2 项默认在 SWRA 单表审查中屏蔽）
SWRA_REVIEWABLE_CAUSES: Tuple[str, ...] = (
    "内容確認・Contents Confirmation",
    "要件定義の不備・Inadequate Requirement Definition",
    "記述ミス・Miswriting",
)

ALL_OFFICIAL_CAUSES: Tuple[str, ...] = (
    "内容確認・Contents Confirmation",
    "要件定義の不備・Inadequate Requirement Definition",
    "記述ミス・Miswriting",
    "要求自体の不備・Inadequate Requirement",
    "情報 (プロジェクト)・Information (Project)",
)


class PointOutItem(BaseModel):
    """单条审查指摘契约（向前兼容 V1 字段，新增溯源、投票与反馈字段设为可选默认值）。"""

    id: str = Field(..., description="指摘UUID")
    category: str = Field(..., description="官方L5原因区分全称")
    severity: str = Field(..., description="重要度：高 / 中 / 低")
    location: str = Field(..., description="精确指摘位置（含シート名、Excel行号、セル座標）")
    description: str = Field(..., description="具体问题描述")
    suggestion: str = Field(..., description="修改建议")
    status: ReviewStatus = Field(default=ReviewStatus.pending, description="处置状态")
    # V2 扩展可选字段
    confidence: float = Field(
        default=1.0,
        ge=0.0,
        le=1.0,
        description="置信度0.0~1.0（投票模式下为vote_count/VOTE_SAMPLES）",
    )
    vote_count: int = Field(default=1, ge=1, description="多轮自洽性投票命中的票数")
    rule_ref: Optional[str] = Field(default=None, description="命中的Domain或硬规则编号")
    reject_reason: Optional[str] = Field(default=None, description="人工标记誤指摘时的驳回理由")
    source_chunk_id: Optional[str] = Field(default=None, description="来源分片ID")
    sheet_name: Optional[str] = Field(default=None, description="来源Sheet名")
    pass_stage: str = Field(default="pass1", description="产出阶段：hard_rule / pass1 / cross_row / critic_kept")


class UpdateStatusRequest(BaseModel):
    """前端更新指摘状态请求体（新增可选 reject_reason）。"""

    point_id: str
    status: ReviewStatus
    reject_reason: Optional[str] = None


class ReviewSession(BaseModel):
    """单文件完整审查会话记录。"""

    id: str
    created_at: str = Field(default_factory=lambda: now_cst().isoformat())
    files: List[str]
    points: List[PointOutItem]
    record_excel_filename: Optional[str] = None
    record_excel_filename_cn: Optional[str] = None
    skill_review_number: Optional[str] = None
    review_number: Optional[str] = None
    domain_ids: List[str] = Field(default_factory=list)


class ReviewResponse(BaseModel):
    """旧版同步接口兼容响应模型。"""

    session_id: str
    points: List[PointOutItem]
    total_count: int
    message: str = Field(default="レビューが完了しました")
    record_excel_path: Optional[str] = None
    record_excel_filename: Optional[str] = None


@dataclass
class ParsedChunk:
    """统一分片契约（同时满足 SWRA 坐标 HTML 区块与 SWI 测试用例）。"""

    chunk_id: str
    label: str
    source_file: str
    sheet_name: str
    stage: DocumentStage
    layout_type: BlockLayoutType
    text_content: str
    excel_row_start: int = 1
    excel_row_end: int = 1
    sticky_header_html: str = ""
    part_index: int = 0
    total_parts: int = 1
    images: List[Tuple[str, bytes]] = field(default_factory=list)
    prompt_kind: str = "swra"
    swi_location: str = ""
    structured_data: Dict[str, Any] = field(default_factory=dict)


@dataclass
class SheetSkeleton:
    """供宏观跨行一致性专审使用的单 Sheet 紧凑骨架。"""

    sheet_name: str
    row_count: int
    skeleton_html: str


@dataclass
class DocumentParseResult:
    """解析器插件的统一输出产物。"""

    source_file: str
    stage: DocumentStage
    global_digest_text: str
    chunks: List[ParsedChunk]
    sheet_skeletons: List[SheetSkeleton] = field(default_factory=list)
    auto_points: List[PointOutItem] = field(default_factory=list)
    raw_workbook_meta: Dict[str, Any] = field(default_factory=dict)


@dataclass
class DomainSkillPack:
    """加载到内存的单个业务 Domain Skill 包。"""

    domain_id: str
    display_name: str
    description: str
    keywords: List[str]
    allowed_causes: List[str]
    skill_markdown: str
    negative_examples: List[Dict[str, str]] = field(default_factory=list)
    hard_rule_checker: Optional[Callable[[DocumentParseResult], List[PointOutItem]]] = None
    is_legacy_cause_skill: bool = False
    legacy_cause_category: Optional[str] = None


@dataclass
class ExportArtifactPaths:
    """报告导出插件返回结果。"""

    jp_excel_path: str
    jp_excel_filename: str
    cn_excel_path: Optional[str] = None
    cn_excel_filename: Optional[str] = None
    used_fallback_template: bool = False


@dataclass
class LLMCallResult:
    """LLM 底层单次调用返回与性能探针数据。"""

    content: Optional[str]
    prompt_tokens: int
    completion_tokens: int
    elapsed_seconds: float
    tokens_per_second: float


@dataclass
class PipelineExecutionContext:
    """推理流水线运行期上下文（解耦 UI 推送、取消事件与断点存储）。"""

    review_id: str
    file_index: int
    filename: str
    thinking_enabled: bool
    schedule_mode: str
    cancel_event: Any
    pause_requested_fn: Callable[[], bool]
    progress_callback: Optional[Callable[[int, int, str, str, int, List[Dict[str, Any]]], None]] = None
    points_callback: Optional[Callable[[List[PointOutItem], str, str], None]] = None
    error_callback: Optional[Callable[[str, str, str, bool], None]] = None


# ================= 四大标准插件槽位契约 =================


@runtime_checkable
class StageParserProtocol(Protocol):
    """槽位1：账票解析与切分插件协议。"""

    stage: DocumentStage

    def can_handle(self, filename: str, file_path: str) -> bool:
        """判定本解析器是否接管该文件。"""
        ...

    def parse(
        self,
        file_path: str,
        filename: str,
        chunk_max_chars: int,
        options: Optional[Dict[str, Any]] = None,
    ) -> DocumentParseResult:
        """执行无损解析与分片；文件损坏或格式非法时抛出 DocumentParseError。"""
        ...


@runtime_checkable
class SkillProviderProtocol(Protocol):
    """槽位2：审查规则与硬校验提供者协议。"""

    def list_available_domains(self) -> List[Dict[str, Any]]:
        """返回前端可选的业务 Domain 列表。"""
        ...

    def match_domains_by_filename(self, filename: str) -> List[str]:
        """按文件名关键词匹配推荐的 domain_id 列表（始终包含 'common_base'）。"""
        ...

    def load_domain_packs(self, domain_ids: List[str]) -> List[DomainSkillPack]:
        """按指定的 domain_id 列表加载持久化业务 Skill 包。"""
        ...

    def get_layout_checklist(self, layout_type: BlockLayoutType) -> str:
        """按分片版式返回 layout_checklists/ 下的静态结构检查文本；无对应清单时返回空字符串。"""
        ...


@runtime_checkable
class ReviewPipelineProtocol(Protocol):
    """槽位3：审查推理流水线协议。"""

    stage: DocumentStage

    def calculate_total_steps(self, parse_result: DocumentParseResult, skills: List[DomainSkillPack]) -> int:
        """计算该文件的进度总步数（供前端进度条初始化）。"""
        ...

    def execute(
        self,
        parse_result: DocumentParseResult,
        skills: List[DomainSkillPack],
        ctx: PipelineExecutionContext,
    ) -> List[PointOutItem]:
        """执行审查（自动跳过已存在 SQLite 断点的分片）；遇早 8 点暂停时抛出 WindowPausedInterrupt。"""
        ...


@runtime_checkable
class ReportExporterProtocol(Protocol):
    """槽位4：报告导出插件协议。"""

    def export(
        self,
        points: List[PointOutItem],
        source_filename: str,
        review_date: datetime,
        output_dir: str,
        generate_chinese: bool = True,
    ) -> ExportArtifactPaths:
        """生成日文版与可选中文版【管理L5】Excel；模板缺失时自动走代码标准生成而不抛异常。"""
        ...
