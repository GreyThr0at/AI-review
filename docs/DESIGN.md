# AI 账票自动审查系统 V2 —— 契约级架构设计文档

> 文档版本：`2.0.0`
> 适用范围：SWRA 阶段全功能闭环交付、SWI 阶段历史功能无损兼容、后续 ASPICE 阶段账票（SYSRA / SWAD / SWDD）插件化扩展底座。
> 硬性原则：本文档定义的所有路径、数据结构、协议签名、SQL 表结构、HTTP 接口字段均为强契约，下游实现模块必须一字不差严格遵循。

---

## 1. 目录结构与模块边界

### 1.1 完整项目目录树

项目根目录保留 `old/` 作为只读对照基线，采用与既有服务端部署拓扑完全一致的 `backend/` + `frontend/` 双目录结构：

```text
<PROJECT_ROOT>/
├── AGENTS.md                                   # 编码智能体硬性工程约束规范
├── 【管理L5】_AIReviewRecord.xlsx               # 可选：官方导出模板（缺失时自动触发无模板标准生成）
├── old/                                        # 【只读基线】同事V1版11个.py与1个.js，严禁修改或直接import
├── docs/
│   ├── DESIGN.md                               # 本文档：契约级架构设计
│   ├── TASKS.md                                # 小模型友好的原子化开发任务单
│   ├── DEPLOYMENT_GUIDE.md                     # 公司Windows电脑本机运行与Linux服务端迁移手顺
│   └── USER_MANUAL.md                          # 日常审查操作与Domain Skill维护说明书
├── domain_skills/                              # 【永久持久化】业务Domain专属Skill库（物理隔离于清理任务之外）
│   ├── common_base/                            # 全SWRA默认必挂载的通用基础规则包
│   │   ├── manifest.json                       # Domain元数据、文件名自动匹配关键词、允许输出的L5原因区分
│   │   ├── skill.md                            # 人类可读可编辑的审查规则与NG/OK正反例样本
│   │   └── hard_rules.py                       # Python确定性跨行与格式硬校验函数
│   ├── memory_mgmt/                            # 业务Domain包示例：メモリ管理
│   └── network_ctrl/                           # 业务Domain包示例：ネットワーク制御
├── layout_checklists/                          # 【永久持久化】静态表格版式结构微清单（按分片版式动态拼入Prompt）
│   ├── state_matrix.md                         # 二维状态迁移表/真值矩阵完备性检查点
│   ├── io_signal_table.md                      # I/O信号与参数定义表完备性检查点
│   ├── condition_action_table.md               # 条件-动作机能要件表完备性检查点
│   └── prose_specification.md                  # 自由文本与前提章节审查检查点
├── review_skills/                              # 【兼容临时目录】网页上传单张ReviewRecord生成的临时批次（R开头目录，30天自动清理）
├── storage/                                    # 【永久持久化】本地数据库目录（物理隔离于清理任务之外）
│   └── aireview.db                             # SQLite单文件数据库（会话、分片断点、误指摘反馈池、SVN历史对齐库）
├── uploads/                                    # 【临时缓存】上传账票、日志压缩包、生成的导出Excel（30天自动清理）
├── frontend/                                   # 前端静态资源目录
│   ├── index.html                              # 单页应用HTML（完整对齐app.js全部DOM ID，新增Domain多选、调度模式与DB导出按钮）
│   ├── style.css                               # 界面样式表
│   └── app.js                                  # 基于old/app.js原味继承升级（新增Domain绑定、誤指摘理由提交、SQLite一键导出xlsx）
├── backend/                                    # 后端Python主包（启动工作目录或PYTHONPATH根）
│   ├── __init__.py                             # 包标识
│   ├── config.py                               # 全局常量、模型配置档(ModelProfile)、隐藏汇报开关、时间窗与限流参数
│   ├── contracts.py                            # 【唯一契约源】全部枚举、Pydantic模型、Dataclass与4大Plugin Protocol定义
│   ├── exceptions.py                           # 统一错误码枚举与自定义异常类
│   ├── database.py                             # SQLite连接管理、WAL模式初始化、DDL自动建表迁移
│   ├── main.py                                 # FastAPI入口与SSE流式控制器（100%兼容旧版URL契约 + 新增扩展接口）
│   ├── core/                                   # 平台核心调度层（严禁包含特定账票格式的硬编码逻辑）
│   │   ├── __init__.py
│   │   ├── registry.py                         # 四大插件槽位注册与动态派发中心
│   │   ├── llm_client.py                       # OpenAI兼容调用封装、配置档协议适配、防思考吞JSON提取、吐字速率计量
│   │   ├── rate_controller.py                  # 夜间时间窗门控器（21:00/24:00~08:00）与16↔4(冷却600秒)自适应并发控制器
│   │   ├── checkpoint_store.py                 # 任务与分片级SQLite断点续审存取器
│   │   ├── feedback_store.py                   # 审查会话持久化与人工「誤指摘+驳回理由」反例池存取器
│   │   └── cleanup_manager.py                  # 白名单安全定时清理器（仅允许扫描uploads/与review_skills/R*）
│   ├── plugins/                                # 可插拔业务实现层（每个插件仅依赖contracts.py/config.py/exceptions.py）
│   │   ├── __init__.py
│   │   ├── parsers/                            # 槽位1：账票解析与切分器
│   │   │   ├── __init__.py
│   │   │   ├── swra_grid_helper.py             # openpyxl底层工具：合并格折叠、三特征区块识别、删除线与drawing.xml提取
│   │   │   ├── swra_openpyxl_parser.py         # SWRA解析插件：输出带坐标极简HTML、粘性表头分片、全局实体摘要、跨行紧凑骨架表
│   │   │   └── swi_legacy_parser.py            # SWI解析插件：无损适配既有SWI测试用例与日志包提取逻辑
│   │   ├── skills/                             # 槽位2：规则与硬校验提供者
│   │   │   ├── __init__.py
│   │   │   ├── domain_skill_provider.py        # 加载domain_skills/、匹配文件名关键词、拼装layout_checklists/、调用hard_rules.py
│   │   │   └── legacy_skill_provider.py        # 兼容加载review_skills/R*批次与网页在线生成临时Skill
│   │   ├── pipelines/                          # 槽位3：审查推理流水线
│   │   │   ├── __init__.py
│   │   │   ├── swra_pipeline.py                # SWRA流水线：硬规则 → Pass-1扫描 → [开关]跨行骨架专审 → [开关]Pass-2 Critic复核去重
│   │   │   └── swi_legacy_pipeline.py          # SWI流水线：1ケース全スキル統合並列レビュー兼容实现
│   │   └── exporters/                          # 槽位4：审查报告导出器
│   │       ├── __init__.py
│   │       └── l5_excel_exporter.py            # 【管理L5】双语模板导出器（内置无模板自动降级生成同结构Excel能力）
│   └── tools/                                  # 开发者/管理员离线CLI工具集
│       ├── __init__.py
│       ├── swi_legacy_core.py                  # 从old/swi_reader_service.py独立迁出的SWI解析与Shift-JIS日志检索实现
│       ├── svn_aligner.py                      # CLI：SVN历史三件套（修改前SWRA+指摘票+修改后SWRA）单元格差分锚定对齐入库
│       ├── skill_distiller.py                  # CLI：从SQLite对齐样本与误指摘反例池蒸馏/更新domain_skills/<domain>/
│       └── backtest_runner.py                  # CLI：基于历史未训练账票执行盲测跑分，输出Precision/Recall对比Markdown报表
└── tests/                                      # Pytest自动化测试套件
    ├── conftest.py
    ├── test_contracts_and_db.py
    ├── test_rate_controller_and_checkpoint.py
    ├── test_swra_openpyxl_parser.py
    ├── test_swra_pipeline_and_critic.py
    ├── test_skill_distiller_and_exporter.py
    └── test_e2e_smoke.py                       # 全链路闭环冒烟测试（验证SWRA/SWI上传→SSE流→L5导出→誤指摘→DB导出xlsx全通）
```

### 1.2 模块职责与严禁跨层调用的 5 条红线

1. **只读基线隔离红线**：`old/` 目录仅作人工比对参考。`backend/`、`frontend/`、`tests/` 中的任何文件严禁出现 `from old import ...` 或读取 `old/` 下的路径。
2. **插件单向依赖红线**：`backend/plugins/` 下的所有子模块仅允许导入 `backend/contracts.py`、`backend/config.py`、`backend/exceptions.py`、`backend/core/llm_client.py`、`backend/core/rate_controller.py`、`backend/core/checkpoint_store.py` 以及 `backend/tools/swi_legacy_core.py`。严禁任何插件反向导入 `backend/main.py`、严禁不同槽位的插件实现类直接互相 `import`。
3. **核心层零业务硬编码红线**：`backend/core/` 仅通过 `contracts.py` 中的 4 个 `Protocol` 接口操纵插件，严禁在 `backend/core/` 中编写针对特定 Excel 列名、`テスト項目`、`SWRA` 的分支代码。
4. **物理清理白名单红线**：`backend/core/cleanup_manager.py` 执行删除前必须校验目标绝对路径，仅允许删除 `<PROJECT_ROOT>/uploads/` 下的过期文件与 `<PROJECT_ROOT>/review_skills/R*` 下的过期临时批次目录。任何触碰 `domain_skills/`、`layout_checklists/`、`storage/` 的删除请求必须立即抛出 `CleanupForbiddenPathError`。
5. **契约唯一真源红线**：所有跨模块传递的数据结构统一定义在 `backend/contracts.py`，其他模块严禁自行定义同名的字典结构或重复的 Pydantic 模型。

---

## 2. 核心数据模型与接口契约

### 2.1 配置与分阶段汇报开关契约 (`backend/config.py`)

所有模型切换、夜间窗口以及供分批次向上汇报使用的隐藏能力开关集中定义于 `backend/config.py`，支持环境变量同名覆盖：

```python
from dataclasses import dataclass
from typing import Dict, Literal

ThinkingControlMode = Literal["qwen3_dual", "openai_reasoning", "disabled"]
JsonOutputMode = Literal["prompt_extract", "json_schema"]
ContextStrategy = Literal["chunked_with_digest", "full_sheet_prefix_cache"]
ScheduleMode = Literal["immediate", "night_window"]


@dataclass(frozen=True)
class ModelProfile:
    """模型能力与限流配置档：切换模型仅需更改 ACTIVE_MODEL_PROFILE"""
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
        api_base_url="http://10.194.146.71:8000/v1",
        api_key="not-needed",
        model_name="/home/ubuntu/data/Qwen3___6-35B-A3B-FP8",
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
        api_base_url="http://10.194.146.71:8000/v1",
        api_key="not-needed",
        model_name="/home/ubuntu/data/Qwen4-100B-FP8",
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
ACTIVE_MODEL_PROFILE: str = "qwen3_35b_a3b_64k"

# ================= 隐藏汇报特性开关（前端不展示，供后台分批次解锁汇报） =================
# 开关1：是否启用长表「抽骨架」宏观跨行一致性专审 Pass
ENABLE_CROSS_ROW_PASS: bool = True
# 开关2：自洽性多次采样投票次数（1=单次扫描基线；设为5时自动启用N=5多轮投票抗随机幻觉与票数置信度分级）
VOTE_SAMPLES: int = 1
# 当 VOTE_SAMPLES > 1 时自动切换的采样温度（避免低温下5次输出趋同失去投票去噪作用）
VOTE_TEMPERATURE: float = 0.6
# 投票保留最低票数阈值（例如5次采样中仅出现1次的孤立随机幻觉直接丢弃，>=2票保留并分级）
VOTE_MIN_KEEP: int = 2
# 开关3：是否启用 Pass-2 Critic 反方工程师挑刺复核与跨规则去重合并（消除5票全错的系统性误报）
ENABLE_CRITIC_PASS: bool = False
# Critic 保留阈值（1~5分，仅保留 >= CRITIC_MIN_SCORE 的指摘）
CRITIC_MIN_SCORE: int = 4

# ================= 夜间批处理时间窗配置（东八区 CST） =================
DEFAULT_SCHEDULE_MODE: ScheduleMode = "immediate"   # 可选 "immediate" 或 "night_window"
NIGHT_WINDOW_START_HHMM: str = "22:00"              # 夜间高并发/批处理开启时刻
NIGHT_WINDOW_END_HHMM: str = "08:00"                # 早间自动优雅暂停时刻
```

### 2.2 核心业务模型与四大插件协议 (`backend/contracts.py`)

```python
from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum
from typing import Any, Callable, Dict, List, Optional, Protocol, Tuple, runtime_checkable
from pydantic import BaseModel, Field


class DocumentStage(str, Enum):
    """账票所属研发阶段标识"""
    swra = "swra"
    swi = "swi"


class BlockLayoutType(str, Enum):
    """解析器识别出的子表版式原型"""
    state_matrix = "state_matrix"                  # 二维状态迁移表 / 真理値表
    io_signal_table = "io_signal_table"            # 入出力信号 / RAM / EEPROM参数定义表
    condition_action_table = "condition_action_table"  # 条件-动作机能要件表
    prose_specification = "prose_specification"    # 自由文本 / 概要前提章节
    diagram_heavy = "diagram_heavy"                # 悬浮图形密集区（含5个及以上drawing形状）
    revision_or_meta = "revision_or_meta"          # 表紙 / 変更履歴 / 目次


class ReviewStatus(str, Enum):
    """指摘处置状态（与V1前端枚举值严格一致）"""
    pending = "未対応"
    completed = "対応完了"
    unnecessary = "修正不要"
    incorrect = "誤指摘"


class TaskLifecycleStatus(str, Enum):
    """后台审查任务全生命周期状态"""
    pending = "pending"
    waiting_skills = "waiting_skills"
    scheduled_night = "scheduled_night"   # 排队待命直至夜间时间窗开启
    running = "running"
    paused_window = "paused_window"       # 到达08:00自动挂起，断点已存SQLite
    completed = "completed"
    error = "error"
    cancelled = "cancelled"


# 官方【管理L5】模板允许的5大原因区分（前3项为单份SWRA可审项，后2项默认在SWRA单表审查中屏蔽）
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
    """单条审查指摘契约（向前兼容V1字段，新增溯源与反馈字段设为可选默认值）"""
    id: str = Field(..., description="指摘UUID")
    category: str = Field(..., description="官方L5原因区分全称")
    severity: str = Field(..., description="重要度：高 / 中 / 低")
    location: str = Field(..., description="精确指摘位置（含シート名、Excel行号、セル座標）")
    description: str = Field(..., description="具体问题描述")
    suggestion: str = Field(..., description="修改建议")
    status: ReviewStatus = Field(default=ReviewStatus.pending, description="处置状态")
    # V2扩展可选字段（旧前端忽略不报错，新功能与SQLite落库使用）
    confidence: float = Field(default=1.0, ge=0.0, le=1.0, description="置信度0.0~1.0（投票模式下为vote_count/VOTE_SAMPLES）")
    vote_count: int = Field(default=1, ge=1, description="多轮自洽性投票命中的票数")
    rule_ref: Optional[str] = Field(default=None, description="命中的Domain或硬规则编号")
    reject_reason: Optional[str] = Field(default=None, description="人工标记誤指摘时的驳回理由")
    source_chunk_id: Optional[str] = Field(default=None, description="来源分片ID")
    sheet_name: Optional[str] = Field(default=None, description="来源Sheet名")
    pass_stage: str = Field(default="pass1", description="产出阶段：hard_rule / pass1 / cross_row / critic_kept")


class UpdateStatusRequest(BaseModel):
    """前端更新指摘状态请求体（新增可选reject_reason）"""
    point_id: str
    status: ReviewStatus
    reject_reason: Optional[str] = None


class ReviewSession(BaseModel):
    """单文件完整审查会话记录"""
    id: str
    created_at: str
    files: List[str]
    points: List[PointOutItem]
    record_excel_filename: Optional[str] = None
    record_excel_filename_cn: Optional[str] = None
    skill_review_number: Optional[str] = None
    review_number: Optional[str] = None
    domain_ids: List[str] = Field(default_factory=list)


@dataclass
class ParsedChunk:
    """统一分片契约（同时满足SWRA坐标HTML区块与SWI测试用例）"""
    chunk_id: str
    label: str
    source_file: str
    sheet_name: str
    stage: DocumentStage
    layout_type: BlockLayoutType
    text_content: str                                # 送入Prompt的主体内容（SWRA为带坐标极简HTML+悬浮框文本）
    excel_row_start: int = 1
    excel_row_end: int = 1
    sticky_header_html: str = ""                     # 分片冻结的多级表头HTML
    part_index: int = 0
    total_parts: int = 1
    images: List[Tuple[str, bytes]] = field(default_factory=list)
    prompt_kind: str = "swra"
    swi_location: str = ""
    structured_data: Dict[str, Any] = field(default_factory=dict)


@dataclass
class SheetSkeleton:
    """供宏观跨行一致性专审使用的单Sheet紧凑骨架"""
    sheet_name: str
    row_count: int
    skeleton_html: str                               # 仅保留行号、大类、触发条件、输出动作核心列


@dataclass
class DocumentParseResult:
    """解析器插件的统一输出产物"""
    source_file: str
    stage: DocumentStage
    global_digest_text: str                          # 全书Sheet目录、全局信号与状态名索引（<=3000字符）
    chunks: List[ParsedChunk]
    sheet_skeletons: List[SheetSkeleton] = field(default_factory=list)
    auto_points: List[PointOutItem] = field(default_factory=list)
    raw_workbook_meta: Dict[str, Any] = field(default_factory=dict)


@dataclass
class DomainSkillPack:
    """加载到内存的单个业务Domain Skill包"""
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
    """报告导出插件返回结果"""
    jp_excel_path: str
    jp_excel_filename: str
    cn_excel_path: Optional[str] = None
    cn_excel_filename: Optional[str] = None
    used_fallback_template: bool = False


@dataclass
class LLMCallResult:
    """LLM底层单次调用返回与性能探针数据"""
    content: Optional[str]
    prompt_tokens: int
    completion_tokens: int
    elapsed_seconds: float
    tokens_per_second: float


@dataclass
class PipelineExecutionContext:
    """推理流水线运行期上下文（解耦UI推送、取消事件与断点存储）"""
    review_id: str
    file_index: int
    filename: str
    thinking_enabled: bool
    schedule_mode: str
    cancel_event: Any                                # threading.Event
    pause_requested_fn: Callable[[], bool]           # 到达08:00且处于night_window模式时返回True
    progress_callback: Optional[Callable[[int, int, str, str, int, List[Dict[str, Any]]], None]] = None
    points_callback: Optional[Callable[[List[PointOutItem], str, str], None]] = None
    error_callback: Optional[Callable[[str, str, str, bool], None]] = None


# ================= 四大标准插件槽位契约 =================

@runtime_checkable
class StageParserProtocol(Protocol):
    """槽位1：账票解析与切分插件协议"""
    stage: DocumentStage

    def can_handle(self, filename: str, file_path: str) -> bool:
        """判定本解析器是否接管该文件"""
        ...

    def parse(
        self,
        file_path: str,
        filename: str,
        chunk_max_chars: int,
        options: Optional[Dict[str, Any]] = None,
    ) -> DocumentParseResult:
        """执行无损解析与分片；文件损坏或格式非法时抛出 DocumentParseError"""
        ...


@runtime_checkable
class SkillProviderProtocol(Protocol):
    """槽位2：审查规则与硬校验提供者协议"""

    def list_available_domains(self) -> List[Dict[str, Any]]:
        """返回前端可选的业务Domain列表：[{domain_id, display_name, keywords, is_default}]"""
        ...

    def match_domains_by_filename(self, filename: str) -> List[str]:
        """按文件名关键词匹配推荐的 domain_id 列表（始终包含 'common_base'）"""
        ...

    def load_domain_packs(self, domain_ids: List[str]) -> List[DomainSkillPack]:
        """按指定的 domain_id 列表加载持久化业务Skill包（并自动附带SQLite最新誤指摘反例）"""
        ...

    def get_layout_checklist(self, layout_type: BlockLayoutType) -> str:
        """按分片版式返回 layout_checklists/ 下的静态结构检查文本；无对应清单时返回空字符串"""
        ...


@runtime_checkable
class ReviewPipelineProtocol(Protocol):
    """槽位3：审查推理流水线协议"""
    stage: DocumentStage

    def calculate_total_steps(self, parse_result: DocumentParseResult, skills: List[DomainSkillPack]) -> int:
        """计算该文件的进度总步数（供前端进度条初始化）"""
        ...

    def execute(
        self,
        parse_result: DocumentParseResult,
        skills: List[DomainSkillPack],
        ctx: PipelineExecutionContext,
    ) -> List[PointOutItem]:
        """执行审查（自动跳过已存在SQLite断点的分片）；遇早8点暂停时抛出 WindowPausedInterrupt"""
        ...


@runtime_checkable
class ReportExporterProtocol(Protocol):
    """槽位4：报告导出插件协议"""

    def export(
        self,
        points: List[PointOutItem],
        source_filename: str,
        review_date: datetime,
        output_dir: str,
        generate_chinese: bool = True,
    ) -> ExportArtifactPaths:
        """生成日文版与可选中文版【管理L5】Excel；模板缺失时自动走代码标准生成而不抛异常"""
        ...
```

### 2.3 异常与错误码规范 (`backend/exceptions.py`)

所有可预期错误统一继承 `AIReviewBaseError(code: str, message: str, http_status: int)`，严禁吞异常或将系统报错伪装成业务 `PointOutItem` 混入 Excel 报告：

| 错误码 (`code`) | 异常类名 | HTTP 状态码 | 触发边界条件与强制处理方式 |
| :--- | :--- | :---: | :--- |
| `ERR_UNSUPPORTED_EXT` | `UnsupportedFileFormatError` | `400` | 上传非 `.xlsx / .xlsm / .csv / .tsv` 账票或非 `.zip / .7z` 日志包时立即拦截返回。 |
| `ERR_DOC_PARSE_FAILED` | `DocumentParseError` | `422` | Excel 损坏、加密无法打开或无任何可见非空 Sheet；记录 `file_error` SSE 事件并继续队列中下一文件。 |
| `ERR_SKILL_NOT_FOUND` | `SkillPackNotFoundError` | `404` | 请求指定的 `domain_id` 或 `skill_review_number` 目录不存在或无有效规则文件。 |
| `ERR_LLM_EXHAUSTED` | `LLMRetryExhaustedError` | `502` | 单分片重试 3 次后仍超时或无合法 JSON；触发 `chunk_error` 回调计数，严禁写入 `PointOutItem` 列表。 |
| `ERR_CLEANUP_FORBIDDEN` | `CleanupForbiddenPathError` | `500` | 清理器目标路径不在 `uploads/` 或 `review_skills/R*` 白名单内；立即中止清理并记录 CRITICAL 日志。 |
| `INT_WINDOW_PAUSED` | `WindowPausedInterrupt` | 内部信号 | `night_window` 模式下到达 `08:00`；流水线保存当前已完成分片至 SQLite，任务状态置为 `paused_window`。 |

### 2.4 SQLite 数据库 Schema 契约 (`storage/aireview.db`)

初始化时强制执行 `PRAGMA journal_mode=WAL;` 与 `PRAGMA foreign_keys=ON;`，确保多线程并发写入安全：

```sql
-- 表1：审查会话主表（替代旧版 data/reviews.json，永久保留）
CREATE TABLE IF NOT EXISTS review_sessions (
    session_id TEXT PRIMARY KEY,
    review_number TEXT NOT NULL,
    skill_review_number TEXT,
    domain_ids_json TEXT NOT NULL DEFAULT '[]',
    files_json TEXT NOT NULL,
    record_excel_filename TEXT,
    record_excel_filename_cn TEXT,
    created_at TEXT NOT NULL
);

-- 表2：审查指摘明细与人工反馈表（点击「誤指摘」及理由直接更新此表，供反例蒸馏使用）
CREATE TABLE IF NOT EXISTS review_points (
    point_id TEXT PRIMARY KEY,
    session_id TEXT NOT NULL,
    source_file TEXT NOT NULL,
    sheet_name TEXT,
    source_chunk_id TEXT,
    category TEXT NOT NULL,
    severity TEXT NOT NULL,
    location TEXT NOT NULL,
    description TEXT NOT NULL,
    suggestion TEXT NOT NULL,
    confidence REAL NOT NULL DEFAULT 1.0,
    vote_count INTEGER NOT NULL DEFAULT 1,
    rule_ref TEXT,
    pass_stage TEXT NOT NULL DEFAULT 'pass1',
    status TEXT NOT NULL DEFAULT '未対応',
    reject_reason TEXT,
    chunk_context_snapshot TEXT,
    updated_at TEXT NOT NULL,
    FOREIGN KEY (session_id) REFERENCES review_sessions(session_id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_points_status ON review_points(status);
CREATE INDEX IF NOT EXISTS idx_points_session ON review_points(session_id);

-- 表3：后台任务断点主表（防止本机休眠、重启或08:00暂停丢失队列）
CREATE TABLE IF NOT EXISTS task_checkpoints (
    review_id TEXT PRIMARY KEY,
    review_number TEXT NOT NULL,
    status TEXT NOT NULL,
    schedule_mode TEXT NOT NULL DEFAULT 'immediate',
    thinking_enabled INTEGER NOT NULL DEFAULT 1,
    payload_json TEXT NOT NULL,
    total_steps INTEGER NOT NULL DEFAULT 0,
    completed_steps INTEGER NOT NULL DEFAULT 0,
    error_message TEXT,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

-- 表4：分片级执行断点表（已成功跑完的分片重启后直接读取缓存跳过LLM调用）
CREATE TABLE IF NOT EXISTS chunk_checkpoints (
    review_id TEXT NOT NULL,
    file_index INTEGER NOT NULL,
    chunk_id TEXT NOT NULL,
    pass_stage TEXT NOT NULL,
    status TEXT NOT NULL,
    points_json TEXT NOT NULL DEFAULT '[]',
    error_message TEXT,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (review_id, file_index, chunk_id, pass_stage),
    FOREIGN KEY (review_id) REFERENCES task_checkpoints(review_id) ON DELETE CASCADE
);

-- 表5：SVN历史三件套（修改前SWRA + ReviewRecord + 修改后SWRA）对齐样本库
CREATE TABLE IF NOT EXISTS svn_aligned_samples (
    sample_id TEXT PRIMARY KEY,
    domain_id TEXT NOT NULL,
    doc_name TEXT NOT NULL,
    sheet_name TEXT NOT NULL,
    coord_range TEXT NOT NULL,
    layout_type TEXT NOT NULL,
    observation TEXT NOT NULL,
    cause_category TEXT NOT NULL,
    countermeasure TEXT NOT NULL,
    is_rejected_by_dev INTEGER NOT NULL DEFAULT 0,
    check_scope TEXT NOT NULL,          -- 取值限定: 'single_row' | 'cross_row' | 'external_unreviewable'
    match_confidence REAL NOT NULL,
    before_html TEXT NOT NULL,
    after_html TEXT NOT NULL,
    diff_summary TEXT NOT NULL,
    atomic_rule_json TEXT,
    created_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_svn_domain ON svn_aligned_samples(domain_id, check_scope);
```

### 2.5 REST API 与 SSE 通信契约 (`backend/main.py`)

保留 V1 全部 14 个既有端点的路径与字段名，新增/扩展以下 4 处契约：

#### (1) `GET /api/domains`（新增：获取可用业务 Domain 列表）
- **Response `200 OK`**：
```json
{
  "default_schedule_mode": "immediate",
  "night_window": {"start": "22:00", "end": "08:00"},
  "domains": [
    {
      "domain_id": "common_base",
      "display_name": "SWRA共通基礎ルール",
      "description": "曖昧表現・境界条件・単位・取消線残存の共通検査",
      "keywords": [],
      "is_default": true
    },
    {
      "domain_id": "memory_mgmt",
      "display_name": "メモリ管理",
      "description": "RAM/EEPROM配置・境界・不揮発データ整合性検査",
      "keywords": ["メモリ", "RAM", "EEPROM", "不揮発", "Flash"],
      "is_default": false
    }
  ]
}
```

#### (2) `POST /api/upload`（向后兼容扩展：`multipart/form-data`）
- 保留全部既有字段：`files`, `thinking_enabled`, `log_files`, `log_map`, `sheet_map`, `skill_files`, `skill_map`, `skill_review_number`。
- 新增可选表单字段：
  - `domain_map`: JSON 字符串，映射文件序号至选定的 `domain_id` 数组，示例 `'{"0": ["common_base", "memory_mgmt"]}'`。未传或为空时，自动调用 `match_domains_by_filename(filename)` 补齐。
  - `schedule_mode`: 字符串，取值 `"immediate"` 或 `"night_window"`；未传时取 `config.DEFAULT_SCHEDULE_MODE`。

#### (3) `PUT /api/sessions/{session_id}/points/{point_id}/status`（扩展驳回理由采集）
- **Request Body**：
```json
{
  "point_id": "a8098c1a-f86e-11da-bd1a-00112444be1e",
  "status": "誤指摘",
  "reject_reason": "上位仕様書SYS-04により初期値は別シート『共通定数』行12で定義済みのため問題なし"
}
```
- **行为契约**：更新 `review_points.status` 与 `review_points.reject_reason`。当 `status == "誤指摘"` 时，同步记录该条指摘对应的 `source_chunk_id` 原文快照，供 `skill_distiller.py` 增量并入对应 Domain Skill 的防误报反例节。

#### (4) `POST /api/review-tasks/{review_id}/resume`（新增：手动恢复被夜间窗口挂起的任务）
- **行为契约**：当任务处于 `paused_window` 或 `scheduled_night` 状态时，将其切换为 `immediate` 模式并立即拉起后台线程从 `chunk_checkpoints` 未完成分片处继续执行。
- **Response `200 OK`**：`{"review_id": "...", "status": "running", "message": "中断箇所からレビューを再開しました"}`。

#### (5) `GET /api/export-db-xlsx`（新增：前端一键导出 SQLite 全库数据为 Excel 工作簿）
- **行为契约**：供前端历史管理页的「DBデータ出力 (.xlsx)」按钮直接触发下载。使用 `openpyxl` 将 SQLite 中的 `review_sessions`、`review_points`（含人工标记的 `誤指摘`、`reject_reason`、`vote_count`、`confidence`）以及 `svn_aligned_samples` 分别导出为同一本 `.xlsx` 的 3 张独立工作表；**所有字符串单元格强制设置 `cell.number_format = '@'` 纯文本格式**，彻底防止 Excel 打开时将 `10-7` 类章节或用例编号篡改为日期。
- **Response `200 OK`**：返回 `FileResponse`（`media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"`，文件名格式 `AIReview_DB_Export_YYYYMMDD_HHMMSS.xlsx`）。

---

## 3. 核心算法规范与关键数据流

### 3.1 SWRA 无损解析与四层防跨行漏检规范 (`swra_openpyxl_parser.py`)

1. **非表示过滤**：跳过 `ws.sheet_state != 'visible'` 的隐藏 Sheet；跳过 `ws.row_dimensions[r].hidden == True` 的隐藏行与隐藏列。
2. **删除线与单元格提取**：读取每个单元格时检查 `cell.font.strike`（及 `CellRichText` 内联字体删除线）。若整格带删除线，文本包裹为 `<del>原文本</del>`；保留换行符转换为 `<br>`。
3. **方眼紙冗余列自动折叠**：在同一区块内，若第 `c` 列从来没有作为非空单元格或合并区域的新起点（即恒为空或恒与 `c-1` 列处于同一水平合并区间），将 `c` 与 `c-1` 折叠为单一逻辑列，保留起始真实 Excel 列字母坐标（如 `c="D20"`）。
4. **三特征子区块切分**：
   - 特征1（连续空行）：连续 `>= 2` 行全空作为自然段落分隔线；
   - 特征2（边框连通域）：连续具备上下左右任一实线边框（`cell.border` 非空）的行归入同一表格区块，与无边框自由文本行切开；
   - 特征3（标题行识别）：区块顶部满足“背景填充色非空（`cell.fill.fill_type == 'solid'` 且非纯白）或整行字体加粗”的连续 1~4 行标记为该区块的 `sticky_header_rows`。
5. **极简坐标 HTML 序列化与粘性表头分片**：
   - 每个表格区块输出 `<table>`，每行 `<tr r="行号">`，每个主单元格 `<td c="列行" rowspan=".." colspan="..">文本</td>`（表头行用 `<th>`）。
   - 单区块字符数 `<= chunk_max_chars` 时整块作为一个 `ParsedChunk`，严禁居中劈开；超过 `chunk_max_chars` 按行切分时，每个子分片头部强制拼接 `sticky_header_rows` 对应的 `<tr>` 以及跨当前行尚未闭合的左侧父级合并单元格文本。
6. **悬浮框提取 (`xl/drawings/drawing*.xml`)**：直接以 `zipfile` 读取 `.xlsx` 内 `xl/workbook.xml`、`xl/_rels/` 与 `xl/drawings/drawing*.xml`，解析 `xdr:twoCellAnchor` / `xdr:oneCellAnchor` 的起始行列（`<xdr:from><xdr:col>` / `<xdr:row>`）及 `<a:t>` 文本，按行号就近挂载到对应 `ParsedChunk` 尾部：`【図形テキスト (Anchor: D32付近)】: ...`。若单 Sheet 含 `>= 5` 个图形对象且无边框表格文本极少，版式标记为 `diagram_heavy`。
7. **全书实体摘要与跨行紧凑骨架表**：
   - `global_digest_text`：汇总全书可见 Sheet 名列表、前 3 列出现的番号/信号名/状态名集合（截断上限 `3000` 字符），作为每个分片的固定全局背景前缀。
   - `SheetSkeleton`：针对有效数据行 `>= 15` 行的表格区块，仅抽取每行的前 4 个有效语义列（或列宽最核心的番号、分类、条件、动作列，单格截断 `80` 字符），生成单 Sheet 紧凑骨架 HTML 供跨行专审 Pass 使用。

### 3.2 主审查执行与夜间调度时序图

```mermaid
sequenceDiagram
    participant U as 浏览器前端 (app.js)
    participant API as FastAPI (main.py)
    participant DB as SQLite (checkpoint/feedback)
    participant RC as RateController (时间窗+16↔4限流)
    participant P as SWRAParserPlugin
    participant S as DomainSkillProvider
    participant PL as SWRAReviewPipeline
    participant LLM as 远端vLLM服务
    participant EX as L5ExcelExporter

    U->>API: POST /api/upload (files, domain_map, schedule_mode)
    API->>P: parse(file_path, chunk_max_chars)
    P-->>API: DocumentParseResult (global_digest + HTML chunks + skeletons)
    API->>S: load_domain_packs(domain_ids)
    S-->>API: List[DomainSkillPack] (含SQLite最新誤指摘反例)
    API->>DB: INSERT task_checkpoints (status=pending/scheduled_night)
    API-->>U: {review_id, review_number, total_steps}
    U->>API: GET /api/review-stream/{review_id} (SSE连接)

    loop 后台工作线程执行每个文件
        RC->>RC: 检查schedule_mode与当前CST时刻(22:00~08:00)
        alt 处于非窗口期且为night_window模式
            RC->>DB: UPDATE status='paused_window'
            RC-->>U: SSE推送 status='paused_window' (早8点优雅挂起)
        else 允许执行
            PL->>PL: Step 1: 执行DomainSkillPack.hard_rule_checker全表硬校验
            PL->>DB: 查询chunk_checkpoints跳过已完成分片
            par Pass-1 并发分片聚焦扫描 (受RC动态信号量16↔4控制)
                PL->>RC: acquire_slot()
                PL->>LLM: [global_digest] + [DomainSkill + LayoutChecklist] + [Chunk坐标HTML]
                LLM-->>PL: JSON指摘数组 + usage.completion_tokens + 耗时
                PL->>RC: report_metrics(tps, status) -> 若TPS跌破阈值则降级至4并发锁定600s
                PL->>DB: UPSERT chunk_checkpoints (pass_stage='pass1')
                PL-->>U: SSE实时推送 progress + points
            end
            opt ENABLE_CROSS_ROW_PASS == True
                PL->>LLM: 宏观跨行专审(SheetSkeleton紧凑骨架表)
                PL->>DB: UPSERT chunk_checkpoints (pass_stage='cross_row')
            end
            opt ENABLE_CRITIC_PASS == True
                PL->>LLM: Pass-2反方工程师复核 + 跨位置重复指摘合并(过滤<4分项)
            end
            API->>EX: export(final_points, generate_chinese=True)
            EX-->>API: 日文版 + 中文版【管理L5】Excel路径
            API->>DB: 写入 review_sessions + review_points
            API-->>U: SSE推送 file_complete / complete
        end
    end
```

### 3.3 离线 SVN 历史三件套对齐、规则溯源与多账票增量蒸馏规范

```mermaid
flowchart LR
    A["SVN历史三件套<br/>1. 修改前SWRA.xlsx<br/>2. ReviewRecord.xlsx<br/>3. 修改后SWRA.xlsx"] --> B["svn_aligner.py<br/>openpyxl双版本单元格Diff<br/>定位真实修改行坐标池"]
    B --> C["锚点+LLM辅助配对<br/>将每条指摘绑定至修改前HTML区块<br/>并标记single_row / cross_row / external"]
    C --> D[("SQLite<br/>svn_aligned_samples表")]
    E[("SQLite<br/>review_points表<br/>status='誤指摘'及驳回理由")] --> F["skill_distiller.py<br/>1. 剔除external不可审项<br/>2. 三路增量归并+2席位示例擂台<br/>3. 写入lineage样本溯源HTML注释"]
    D --> F
    F --> G["domain_skills/&lt;domain_id&gt;/<br/>skill.candidate.md → skill.md<br/>(支持[LOCKED]人工锁保护)"]
    G --> H["backtest_runner.py<br/>盲测跑分输出Precision/Recall对比表"]
```

#### 离线增量蒸馏与软溯源 4 条硬规范 (`skill_distiller.py`)
1. **软溯源注释打标与运行时剥离**：生成的 `skill.md` 中每条规则标题下方必须写入单行 HTML 注释 `<!-- lineage: sample_ids=[...] | sources=[文件名#Sheet名!行区间] | hit_count=N -->`，供与 Domain Leader 开会时快速回查 SQLite 原始记录；`DomainSkillProvider` 加载 `skill.md` 组装推理 Prompt 时，自动用正则剥离全部 `<!-- lineage: ... -->` 注释，确保 `domain_skills/` 目录脱离原 `.db` 文件拷贝至任何空库服务器均可 100% 独立运行。
2. **人工锁定保护（`[LOCKED]`）**：规则标题含 `[LOCKED]` 标记（代表经 Domain Leader 人工拍板定稿）时，增量蒸馏器严禁改写该规则的定义与检测条件正文，仅允许累加 `hit_count` 并在候选报告中推荐新增免责反例。
3. **多账票三路增量归并 + 2 席位示例擂台制**（防止多份账票迭代后规则重复或示例无限膨胀）：
   - 每条规则固定容量上限：**最多 2 个 `NG → OK` 正例** + **最多 2 个防误报免责反例**；
   - 新账票抽取的原子规则卡与存量规则逐一比对：① **完全同质**则不新增规则，仅在示例未满 2 个或新示例版式互补且更精炼时替换旧例 2；② **同主题子条件扩展**则仅在该规则确认要点列表下追加子项；③ **全新盲区**则在末尾追加为新规则编号；
   - 增量合并默认先写入同目录 `skill.candidate.md` 并打印变更摘要，传入 `--apply` 参数时正式覆盖 `skill.md`。

### 3.4 多轮自洽性投票（`VOTE_SAMPLES`）与坐标锚点归桶规范 (`swra_pipeline.py`)

1. **单次模式（`VOTE_SAMPLES == 1`）**：使用 `ModelProfile.temperature`（默认 `0.2`）每个分片调用 1 次。
2. **多轮投票抗幻觉模式（`VOTE_SAMPLES > 1`，推荐值 `5`）**：
   - 自动将单次调用采样温度切换为 `config.VOTE_TEMPERATURE`（`0.6`），对同一分片执行 `N` 次采样（共享相同前缀以命中 vLLM Prefix Cache）；
   - **坐标锚点语义归桶（Coordinate Bucketing）**：从每条候选指摘的 `location` 中提取 `(sheet_name, primary_excel_row)`。若两条来自不同轮次的指摘处于同一 `sheet_name`、行号差值 `<= 1`（或均指向同一单元格坐标），且所属 `category` 一致或核心关键词重合率 `>= 0.35`，归入同一投票桶；
   - **票数过滤与置信度映射**（以 `VOTE_SAMPLES = 5` 为准）：
     - `vote_count < VOTE_MIN_KEEP`（即 `1/5` 票）：判定为小模型单次随机幻觉，直接丢弃；
     - `vote_count == 2`（`2/5` 票）：保留，`confidence = 0.4`，在 `description` 头部自动冠以 `【要確認・低確信(2/5)】` 提示人工重点甄别；
     - `vote_count == 3`（`3/5` 票）：保留，`confidence = 0.6`（基本可信）；
     - `vote_count >= 4`（`4/5` 或 `5/5` 票）：保留，`confidence = vote_count / 5.0`（高可信），桶内选取 `description` 与 `suggestion` 信息最完整的一条作为合并代表输出。
