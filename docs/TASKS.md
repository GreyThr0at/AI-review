# AI 账票自动审查系统 V2 —— 原子化开发任务拆解单

> 编排原则：
> 1. 所有任务按拓扑依赖顺序编号（`T01` 至 `T19`），每个任务新增或修改的业务文件严格控制在 **1 至 3 个** 以内，确保单次对话即可闭环完成。
> 2. 标注 `[Fast/小模型]` 的任务边界完全确定，可直接交由低成本快速模型执行；标注 `[旗舰模型]` 的任务涉及复杂表格空间压缩、状态机并发控制或多段提示词协同，建议交由高推理能力模型执行。
> 3. 任何任务均不得修改 `old/` 目录下的任何文件，且在 `T02` 完成后严禁擅自更改 `backend/contracts.py` 中的公开签名。

---

## 阶段 A：底座契约、持久化存储与并发调度内核

### T01：全局模型配置档、隐藏汇报开关与统一异常体系初始化
- **目标**：创建后端包结构，落实多模型切换配置档（`ModelProfile`）、分批次汇报隐藏开关及标准错误码异常类。
- **涉及文件**：
  1. `backend/__init__.py`
  2. `backend/config.py`
  3. `backend/exceptions.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.1` 节（`ModelProfile`、`MODEL_PROFILES`、`ACTIVE_MODEL_PROFILE`、`ENABLE_CROSS_ROW_PASS`、`VOTE_SAMPLES`、`VOTE_TEMPERATURE`、`VOTE_MIN_KEEP`、`ENABLE_CRITIC_PASS`、`NIGHT_WINDOW_START_HHMM`）与第 `2.3` 节（`AIReviewBaseError` 及 6 个子类错误码）。
- **验收标准**：在项目根目录执行 `python -c "from backend.config import MODEL_PROFILES, ACTIVE_MODEL_PROFILE, VOTE_SAMPLES, VOTE_MIN_KEEP; from backend.exceptions import CleanupForbiddenPathError; assert ACTIVE_MODEL_PROFILE in MODEL_PROFILES and VOTE_SAMPLES >= 1 and VOTE_MIN_KEEP == 2; print('T01_OK')"`，退出码为 `0` 且终端打印 `T01_OK`。
- **建议模型层级**：`[Fast/小模型]`

---

### T02：唯一核心数据模型与四大插件协议（Protocol）固化
- **目标**：编写系统唯一契约真源 `backend/contracts.py`，写死所有跨层传递的 Pydantic 模型、Dataclass 与 4 个 `@runtime_checkable` 插件接口。
- **涉及文件**：
  1. `backend/contracts.py`
  2. `backend/core/__init__.py`
  3. `backend/plugins/__init__.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.2` 节全部枚举（`DocumentStage`、`BlockLayoutType`、`ReviewStatus`、`TaskLifecycleStatus`）、数据类（`PointOutItem`、`UpdateStatusRequest`、`ReviewSession`、`ParsedChunk`、`SheetSkeleton`、`DocumentParseResult`、`DomainSkillPack`、`ExportArtifactPaths`、`LLMCallResult`、`PipelineExecutionContext`）及 4 个 `Protocol`。
- **验收标准**：执行 `python -c "from backend.contracts import PointOutItem, StageParserProtocol, SkillProviderProtocol, ReviewPipelineProtocol, ReportExporterProtocol; p = PointOutItem(id='1', category='記述ミス・Miswriting', severity='中', location='Sheet1 R5', description='d', suggestion='s'); assert p.status.value == '未対応'; print('T02_OK')"`，退出码为 `0` 且输出 `T02_OK`。
- **建议模型层级**：`[旗舰模型]`

---

### T03：SQLite WAL 数据库建表、分片断点状态机、误指摘反馈存储与全库导出 `.xlsx`
- **目标**：实现单文件 SQLite 连接器，封装会话持久化（继承 `old/storage_service.py` 公开语义）、人工「誤指摘+驳回理由」存取、分片级断点续审读写、以及强制文本格式 `'@'` 的全库 `.xlsx` 导出函数。
- **涉及文件**：
  1. `backend/database.py`
  2. `backend/core/checkpoint_store.py`
  3. `backend/core/feedback_store.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.4` 节全部 5 张 SQLite 表（`review_sessions`、`review_points`、`task_checkpoints`、`chunk_checkpoints`、`svn_aligned_samples`）及第 `2.5` 节 `(5)` 全库 `.xlsx` 纯文本单元格格式规范。
- **验收标准**：执行临时脚本初始化测试库，写入含章节号 `"10-7"` 的会话与 `誤指摘` 记录，调用导出 `.xlsx` 函数并用 `openpyxl` 读取验证 3 张工作表齐全且 `"10-7"` 所在单元格 `number_format == '@'`，重启连接后断点数据可完整读回。
- **建议模型层级**：`[Fast/小模型]`

---

### T04：白名单物理隔离定时清理服务与底座契约单元测试
- **目标**：实现仅允许清理 `uploads/` 与 `review_skills/R*` 的安全清理调度器，彻底根除旧版 30 天误删正式 Domain Skill 与数据库的风险，并补齐存储层单测。
- **涉及文件**：
  1. `backend/core/cleanup_manager.py`
  2. `tests/conftest.py`
  3. `tests/test_contracts_and_db.py`
- **遵循契约**：`docs/DESIGN.md` 第 `1.2` 节红线 4（清理路径白名单校验）与第 `2.3` 节 `CleanupForbiddenPathError`。
- **验收标准**：执行 `pytest tests/test_contracts_and_db.py -v`，验证：① `uploads/` 下模拟过期 31 天的临时文件被成功清理；② 传入 `domain_skills/` 或 `storage/` 路径给清理函数时必定抛出 `CleanupForbiddenPathError`；全部用例 `PASSED`。
- **建议模型层级**：`[Fast/小模型]`

---

### T05：四大插件注册中心与分时自适应并发限流器（`16↔4` 冷却 `600s` + 时间窗挂起）
- **目标**：实现 `PluginRegistry` 插件装配中心，以及支持夜间窗口（`22:00~08:00`）早八点优雅暂停与单流吐字速率跌破阈值自动由 `16` 并发降级回 `4` 并发（冷却 `600` 秒后恢复）的 `RateController`。
- **涉及文件**：
  1. `backend/core/registry.py`
  2. `backend/core/rate_controller.py`
  3. `tests/test_rate_controller_and_checkpoint.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.1` 节并发与时间窗参数、第 `2.2` 节四大 `Protocol`、第 `2.3` 节 `WindowPausedInterrupt`、第 `3.2` 节限流状态转移规则。
- **验收标准**：执行 `pytest tests/test_rate_controller_and_checkpoint.py -v`，覆盖并通过以下 3 项断言：① 夜间窗口内初始并发上限为 `16`；② 模拟上报低吐字速率（低于 `baseline * 0.45`）或 HTTP `429` 后并发上限立即降为 `4`，模拟时钟推进 `600` 秒后自动恢复为 `16`；③ `night_window` 模式下模拟时钟到达 `08:01` 时 `check_or_pause()` 准确触发挂起信号。
- **建议模型层级**：`[旗舰模型]`

---

### T06：多配置档 LLM 客户端封装（防思考混入吞 JSON 修复 + 速率探针）
- **目标**：基于 OpenAI Python SDK 实现统一 `LLMClient`，支持 `ModelProfile` 无缝切换、双保险关闭/开启思考、反向括号栈安全提取末尾 JSON（彻底修复旧版思考文本中出现方括号误吞真实指摘的缺陷）并采集 `tokens_per_second`。
- **涉及文件**：
  1. `backend/core/llm_client.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.1` 节 `ModelProfile`、第 `2.2` 节 `LLMCallResult`、第 `2.3` 节 `LLMRetryExhaustedError`。
- **验收标准**：执行内置离线 Mock 解析自检命令 `python -m backend.core.llm_client --self-test`（不连接远端 GPU），输入包含英文思考文本 `"Wait, checking ["Signal_A"] in row 5... Here is output:\n[{"category":"記述ミス・Miswriting","severity":"低","location":"A1","description":"誤字","suggestion":"修正"}]"` 的模拟响应，断言准确提取出末尾 1 条字典指摘而非空数组，打印 `T06_OK`。
- **建议模型层级**：`[旗舰模型]`

---

## 阶段 B：SWRA 无损解析插件与 SWI 遗产兼容插件

### T07：SWRA 网格压缩底层助手（方眼紙折叠、三特征切块、`<del>` 删除线与 `drawing.xml` 提取）
- **目标**：使用 `openpyxl` 与 `zipfile` XML 解析实现不依赖固定表头的底层 Excel 几何压缩器，解决合并单元格展开、冗余排版列折叠、单元格及富文本删除线标注、三特征（空行+边框+着色加粗标题行）区块切分及悬浮图形文字提取。
- **涉及文件**：
  1. `backend/plugins/parsers/__init__.py`
  2. `backend/plugins/parsers/swra_grid_helper.py`
- **遵循契约**：`docs/DESIGN.md` 第 `3.1` 节第 1、2、3、4、6 条算法规范。
- **验收标准**：使用脚本在内存中用 `openpyxl` 构造含 25 列合并方眼紙、3 层表头、带 `strike=True` 删除线单元格、隐藏 Sheet 的测试工作簿，调用 `swra_grid_helper` 验证隐藏 Sheet 被跳过、删除线输出 `<del>`、第 15 列之后的合并列数据完整保留零丢失。
- **建议模型层级**：`[旗舰模型]`

---

### T08：SWRA 解析插件主类（坐标极简 HTML、粘性表头分片、全局摘要与跨行紧凑骨架表）
- **目标**：实现符合 `StageParserProtocol` 的 `SWRAOpenpyxlParser`，产出带真实坐标（`r="20"`, `c="D20"`）的极简 HTML 分片、超长表冻结表头与左侧合并父级条件、`<=3000` 字符全书实体摘要索引及供跨行专审使用的紧凑骨架表。
- **涉及文件**：
  1. `backend/plugins/parsers/swra_openpyxl_parser.py`
  2. `tests/test_swra_openpyxl_parser.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.2` 节 `StageParserProtocol`、`ParsedChunk`、`SheetSkeleton`、`DocumentParseResult` 及第 `3.1` 节第 5、7 条规范。
- **验收标准**：执行 `pytest tests/test_swra_openpyxl_parser.py -v`，验证：① `isinstance(SWRAOpenpyxlParser(), StageParserProtocol)` 为 `True`；② 当单表超出 `chunk_max_chars` 被分为 2 片时，第 2 片的 `text_content` 头部依然完整包含多级 `<th>` 表头行与左侧跨行父分类；③ `sheet_skeletons` 准确生成紧凑骨架；全部用例 `PASSED`。
- **建议模型层级**：`[旗舰模型]`

---

### T09：SWI 既有功能无损兼容封装（独立迁出核心并包裹为标准插件）
- **目标**：将同事已验证成熟的 SWI 测试用例解析、Shift-JIS 嵌套日志包检索与单用例全规则并发审查逻辑独立迁入新架构，不改动原有业务判定逻辑，确保网页上传 SWI 账票与日志压缩包功能零退化。
- **涉及文件**：
  1. `backend/tools/__init__.py`
  2. `backend/tools/swi_legacy_core.py`
  3. `backend/plugins/parsers/swi_legacy_parser.py`
- **遵循契约**：`docs/DESIGN.md` 第 `1.2` 节红线 1（不直接 `import old`）与第 `2.2` 节 `StageParserProtocol`。
- **验收标准**：执行 `python -c "from backend.plugins.parsers.swi_legacy_parser import SWILegacyParser; from backend.contracts import StageParserProtocol; p = SWILegacyParser(); assert isinstance(p, StageParserProtocol); assert p.can_handle('パルス再生_SWI成績書.xlsx', ''); assert not p.can_handle('指令調停_SWRA.xlsx', ''); print('T09_OK')"`，输出 `T09_OK`。
- **建议模型层级**：`[Fast/小模型]`

---

## 阶段 C：Domain Skill 体系、多段审查流水线与 L5 双语导出

### T10：预置静态表格版式结构微清单（状态矩阵 / I/O 信号表 / 条件动作表）
- **目标**：编写 3 份高密度、零废话的日文表格结构通用审查微清单，供流水线在识别出对应子表版式时动态拼入 Prompt。
- **涉及文件**：
  1. `layout_checklists/state_matrix.md`
  2. `layout_checklists/io_signal_table.md`
  3. `layout_checklists/condition_action_table.md`
- **遵循契约**：`docs/DESIGN.md` 第 `1.1` 节 `layout_checklists/` 目录职责与第 `2.2` 节 `BlockLayoutType` 枚举名一一对应。
- **验收标准**：检查 3 个文件均存在、编码为 `UTF-8`、单文件长度控制在 `400~1500` 字符之间，分别明确列出状态死锁与空白迁移格检查点、信号单位/范围/初期值/异常值检查点、触发条件互斥完备与动作边界（`以上/超える`）检查点。
- **建议模型层级**：`[Fast/小模型]`

---

### T11：预置自由文本版式微清单与默认通用基础 Domain Skill 包（`common_base`）
- **目标**：完成第 4 份自由文本版式清单，并创建全 SWRA 默认必挂载的 `domain_skills/common_base/` 基础规则包与示例 Domain 目录骨架。
- **涉及文件**：
  1. `layout_checklists/prose_specification.md`
  2. `domain_skills/common_base/manifest.json`
  3. `domain_skills/common_base/skill.md`
- **遵循契约**：`docs/DESIGN.md` 第 `2.2` 节 `SWRA_REVIEWABLE_CAUSES` 与第 `2.5` 节 `GET /api/domains` 元数据字段格式。
- **验收标准**：使用 `python -c "import json; m=json.load(open('domain_skills/common_base/manifest.json', encoding='utf-8')); assert m['domain_id']=='common_base' and m['is_default'] is True; print('T11_OK')"` 校验通过，且 `skill.md` 内包含明确的日文曖昧表現（`適切に`、`など`、`必要に応じて`）检测规则及 NG/OK 正反例对比。
- **建议模型层级**：`[Fast/小模型]`

---

### T12：Python 全表跨行硬规则钩子与双轨 `SkillProvider` 插件实现
- **目标**：编写 `common_base` 的 Python 全表硬校验函数（检测要件番号重复、取消线未清理干净、必填核心格全空），并实现加载 `domain_skills/`（同时自动合并 SQLite 最新人工 `誤指摘` 反例）及兼容旧版 `review_skills/R*` 批次的 `SkillProvider`。
- **涉及文件**：
  1. `domain_skills/common_base/hard_rules.py`
  2. `backend/plugins/skills/__init__.py`
  3. `backend/plugins/skills/domain_skill_provider.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.2` 节 `SkillProviderProtocol`、`DomainSkillPack` 与第 `3.3` 节软溯源注释运行时剥离规范。
- **验收标准**：执行 Python 验证脚本确认：① `isinstance(DomainSkillProvider(...), SkillProviderProtocol)` 为 `True`；② `match_domains_by_filename("【管理L5】【メモリ】RAM配置_SWRA.xlsx")` 在存在 `memory_mgmt` 清单时准确返回 `["common_base", "memory_mgmt"]`；③ 加载含 `<!-- lineage: ... -->` 的 `skill.md` 后输出的 `skill_markdown` 已干净剥离溯源注释；④ `hard_rules.py` 能对含重复 ID 的模拟 `DocumentParseResult` 100% 检出指摘。
- **建议模型层级**：`[Fast/小模型]`

---

### T13：兼容旧版在线临时生成 Skill 适配器与 SWI 流水线插件
- **目标**：将同事旧版基于单张 `ReviewRecord.xlsx` 在线创建临时批次 Skill 的能力及 SWI ケース並列流水线封装为独立插件模块，保持与 V1 API 100% 兼容。
- **涉及文件**：
  1. `backend/plugins/skills/legacy_skill_provider.py`
  2. `backend/plugins/pipelines/__init__.py`
  3. `backend/plugins/pipelines/swi_legacy_pipeline.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.2` 节 `ReviewPipelineProtocol` 及 `DomainSkillPack(is_legacy_cause_skill=True)`。
- **验收标准**：执行契约类型检查脚本确认 `SWILegacyPipeline` 满足 `ReviewPipelineProtocol`，且 `legacy_skill_provider.py` 可正常解析含 `指摘/Observation`、`原因区分/Cause Category`、`対策/Countermeasure` 三列的测试工作簿。
- **建议模型层级**：`[Fast/小模型]`

---

### T14：SWRA 多阶段审查推理流水线（硬规则 + 聚焦扫描 + `N=5` 投票分级开关 + 跨行骨架开关 + Critic 开关）
- **目标**：实现核心 `SWRAReviewPipeline`：串联全表硬规则、单次多分类并发扫描、受 `VOTE_SAMPLES` 控制的多轮自洽性投票与坐标锚点归桶（`<2` 票丢弃、`2/5` 标低置信度、`3/5` 基本可信、`4~5/5` 高可信）、SQLite 分片断点续跑、受 `ENABLE_CROSS_ROW_PASS` 控制的紧凑骨架跨行专审、以及受 `ENABLE_CRITIC_PASS` 控制的反方挑刺复核去重。
- **涉及文件**：
  1. `backend/plugins/pipelines/swra_pipeline.py`
  2. `tests/test_swra_pipeline_and_critic.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.1` 节三大隐藏开关、第 `2.2` 节 `ReviewPipelineProtocol`、第 `3.2` 节主时序与第 `3.4` 节多轮投票归桶规范。
- **验收标准**：执行 `pytest tests/test_swra_pipeline_and_critic.py -v`（使用离线 Mock `LLMClient`）：① 验证 `VOTE_SAMPLES=5` 时，5 轮中仅出现 1 次的随机指摘被丢弃、出现 2 次的不同措辞同坐标指摘被归桶合并且冠以 `【要確認・低確信(2/5)】`（`confidence==0.4`）、出现 4 次的指摘 `confidence==0.8`；② 验证 `ENABLE_CRITIC_PASS=True` 时剔除 `<4` 分误报；③ 验证已在 `chunk_checkpoints` 中的分片不重复请求模型；全部 `PASSED`。
- **建议模型层级**：`[旗舰模型]`

---

### T15：【管理L5】官方模板双语 Excel 导出插件（含无模板自动降级保护）
- **目标**：实现 `L5ExcelExporter` 插件，存在 `【管理L5】_AIReviewRecord.xlsx` 时保持与同事 V1 完全一致的样式复制、封面版号、自适应行高、子原因映射及中文翻译版 `_CN.xlsx` 生成；本机缺失模板文件时自动用 `openpyxl` 生成同表头列结构的标准 Excel 文件而不报错。
- **涉及文件**：
  1. `backend/plugins/exporters/__init__.py`
  2. `backend/plugins/exporters/l5_excel_exporter.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.2` 节 `ReportExporterProtocol`、`ExportArtifactPaths`。
- **验收标准**：在移走模板文件的临时目录下调用 `L5ExcelExporter.export(...)` 输入 35 条测试指摘（超原模板 30 行上限），断言成功生成 `.xlsx` 文件、`used_fallback_template is True`，且 `openpyxl` 重新打开验证第 6~40 行数据、原因区分与子原因列完整无误。
- **建议模型层级**：`[Fast/小模型]`

---

## 阶段 D：前后端装配与管理员离线炼丹 CLI 工具链

### T16：FastAPI 主服务装配升级与端到端闭环冒烟测试（确保与 V1 旧系统 100% 同级跑通）
- **目标**：以 `old/main.py` 成熟的任务队列与 SSE 消息协议为母本结构化升级出 `backend/main.py`，通过 `PluginRegistry` 装配四大插件，保留 V1 全部 14 个路由，新增 `GET /api/domains`、`POST /api/review-tasks/{review_id}/resume`、`GET /api/export-db-xlsx`，并编写覆盖上传→SSE流→L5导出→误指摘更新→DB导出全链路的闭环冒烟测试。
- **涉及文件**：
  1. `backend/main.py`
  2. `tests/test_e2e_smoke.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.5` 节全部 REST API 与 SSE 消息格式契约、第 `1.2` 节模块边界红线。
- **验收标准**：执行 `pytest tests/test_e2e_smoke.py -v`：在离线 Mock LLM 下真实跑通 ① 上传多 Sheet 不规则 SWRA `.xlsx` 并消费 SSE 流直至 `complete` 且成功生成下载 L5 Excel；② 上传 SWI `.xlsx` 并跑通兼容分支；③ 提交 `誤指摘` 与驳回理由后调用 `GET /api/export-db-xlsx` 下载并校验导出的数据库 `.xlsx`；全部 `PASSED`。
- **建议模型层级**：`[旗舰模型]`

---

### T17：前端页面契约补全与原味继承升级（Domain 多选、夜间调度、誤指摘理由、一键导出 DB 为 `.xlsx`）
- **目标**：构建与 `old/app.js` 全部 DOM ID 严格对齐的 `frontend/index.html` 和 `frontend/style.css`，并在原味继承 `old/app.js` 全部 2600 行既有交互的基础上微创增量挂载：① SWRA 文件行展示业务 Domain 多选框；② 支持选择「即時実行 / 夜間ウィンドウ実行」及挂起任务「再開」按钮；③ 点击「誤指摘」弹出理由输入框；④ 历史页顶部新增「DBデータ出力 (.xlsx)」下载按钮。
- **涉及文件**：
  1. `frontend/index.html`
  2. `frontend/style.css`
  3. `frontend/app.js`
- **遵循契约**：`docs/DESIGN.md` 第 `2.5` 节全部前端请求参数与响应 JSON 结构。
- **验收标准**：执行 `node --check frontend/app.js`（若本机无 Node 则用 Python 脚本校验全部 `getElementById` 引用的 ID 在 `frontend/index.html` 中 100% 存在且无缺失），并启动 `uvicorn` 验证 `GET /` 返回 `200` 完整 HTML。
- **建议模型层级**：`[Fast/小模型]`

---

### T18：管理员离线 CLI 工具（一）：SVN 历史三件套差分锚定对齐入库器
- **目标**：实现命令行工具 `backend/tools/svn_aligner.py`，支持批量扫描指定目录下的《修改前 SWRA + ReviewRecord + 修改后 SWRA》（同时兼容无修改前版本时的双文件退化对齐），通过单元格级 Before/After Diff 坐标池 + 锚点正则 + 可选 LLM 语义确认，将每条历史指摘与对应原表 HTML 片段绑定写入 SQLite `svn_aligned_samples` 表。
- **涉及文件**：
  1. `backend/tools/svn_aligner.py`
- **遵循契约**：`docs/DESIGN.md` 第 `2.4` 节 `svn_aligned_samples` 表结构与第 `3.3` 节离线对齐数据流。
- **验收标准**：用脚本构造一组模拟的“修改前.xlsx + 指摘票.xlsx + 修改后.xlsx”，执行 `python -m backend.tools.svn_aligner --domain memory_mgmt --before ... --record ... --after ... --offline-only`，断言成功将指摘与发生变更的 HTML 区块对齐写入 SQLite，`svn_aligned_samples` 记录数与有效指摘数一致。
- **建议模型层级**：`[旗舰模型]`

---

### T19：管理员离线 CLI 工具（二）：带软溯源与 2 席位示例擂台的增量 Skill 蒸馏器及盲测跑分器
- **目标**：实现 `skill_distiller.py`（支持写入 `<!-- lineage: ... -->` 样本溯源注释、`[LOCKED]` 人工规则保护锁、多账票三路增量归并与 2 席位正反例擂台替换、以及 `--export-xlsx` 导出溯源对照表）与 `backtest_runner.py`（盲测跑分输出 Markdown 精度对比报告）。
- **涉及文件**：
  1. `backend/tools/skill_distiller.py`
  2. `backend/tools/backtest_runner.py`
  3. `tests/test_skill_distiller_and_exporter.py`
- **遵循契约**：`docs/DESIGN.md` 第 `1.1` 节 `domain_skills/` 结构与第 `3.3` 节离线增量蒸馏 4 条硬规范。
- **验收标准**：执行 `pytest tests/test_skill_distiller_and_exporter.py -v`：验证先后喂入第 1 张和第 2 张账票样本执行增量蒸馏时，`[LOCKED]` 规则正文不被篡改、同类规则合并后单条规则正例数 `<=2`、且每条规则包含 `<!-- lineage: ... -->` 溯源注释；执行全量 `pytest -v` 100% 通过。
- **建议模型层级**：`[旗舰模型]`

---

### T20：交付成果物文档编写（公司电脑本机手顺、服务端接口说明与用户使用说明书）
- **目标**：编写面向现场工程师、Domain Leader 与运维部署同事的完整操作手册，覆盖公司 Windows 电脑防休眠夜间批处理配置、Linux 服务器迁移接口、SVN 历史数据批量炼制 Domain Skill 手顺及与 Domain Leader 审阅增删规则的标准工作流。
- **涉及文件**：
  1. `docs/DEPLOYMENT_GUIDE.md`
  2. `docs/USER_MANUAL.md`
- **遵循契约**：`docs/DESIGN.md` 全部配置项名称、CLI 命令参数与目录路径。
- **验收标准**：人工核对文档中的所有命令路径、环境变量名、配置开关名与 `backend/config.py` 和 CLI 工具 `argparse` 定义 100% 吻合，无任何死链或未定义参数。
- **建议模型层级**：`[Fast/小模型]`
