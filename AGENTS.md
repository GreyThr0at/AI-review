# AGENTS.md —— AI 编码硬性工程约束规范

本仓库所有模块开发必须无条件遵守以下 8 条硬约束，违反任一条即视为交付不合格：

1. **契约神圣不可篡改原则**：`docs/DESIGN.md` 与 `backend/contracts.py` 是全局唯一契约真源。执行具体业务任务时，严禁私自重命名、删减或篡改 `backend/contracts.py` 中的类名、方法签名、字段类型、SQLite 表名及 REST/SSE 接口 JSON 键名。
2. **只读基线物理隔离原则**：根目录下的 `old/` 文件夹为 V1 历史对照基线，严禁修改、删除或格式化 `old/` 内的任何文件；`backend/` 与 `tests/` 下任何代码严禁出现 `import old` 或访问 `old/` 文件路径。
3. **插件层单向依赖红线**：`backend/plugins/` 各子包（`parsers`、`skills`、`pipelines`、`exporters`）仅允许依赖 `backend/contracts.py`、`backend/config.py`、`backend/exceptions.py` 及 `backend/core/` 基础设施服务；严禁插件反向导入 `backend/main.py`，严禁不同槽位的插件实现类直接互相导入。
4. **持久化资产免清理红线**：`domain_skills/`、`layout_checklists/`、`storage/` 属于永久核心资产目录。任何文件清理逻辑必须执行物理白名单路径校验（仅限 `uploads/` 与 `review_skills/R*`），触碰核心资产路径必须立即抛出 `CleanupForbiddenPathError`。
5. **技术栈与编码环境规范**：Python 兼容 `3.10+`，Web 框架固定使用 `FastAPI + Uvicorn`，数据校验使用 `Pydantic v2`，Excel 解析与写入统一使用 `openpyxl`（SWRA 解析严禁退回 `pandas.to_string()` 或设置列数截断），数据库固定使用标准库 `sqlite3`（强制开启 `WAL` 模式），所有文本读写显式指定 `encoding="utf-8"`，时间戳统一使用东八区（`Asia/Shanghai`）。
6. **错误不伪装指摘红线**：当 LLM 调用超时、JSON 解析彻底失败或单分片重试耗尽时，必须抛出 `LLMRetryExhaustedError` 或通过 `error_callback` 上报 `chunk_error` 计数，严禁把系统报错文本包装成业务 `PointOutItem` 混入最终导出的【管理L5】Excel 报告。
7. **分阶段汇报开关保密原则**：`ENABLE_CROSS_ROW_PASS`、`VOTE_SAMPLES` 与 `ENABLE_CRITIC_PASS` 属于后端配置级演进开关，仅在 `backend/config.py`（及环境变量）中暴露，严禁在普通前端网页 `frontend/` 上渲染这三个开关的 UI 控件。
8. **单任务原子闭环与测试必过原则**：每次仅执行 `docs/TASKS.md` 中指定的单个 Task，单次修改业务文件不超过 3 个；任务结束前必须实际运行该 Task 规定的验收命令与关联 `pytest` 用例（单元测试中涉及 LLM 调用一律使用离线 Mock，不得强依赖远端 GPU 在线），确认退出码为 `0` 后方可报完工。
