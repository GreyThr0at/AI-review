# AI 账票自动 Review 系统 V2 —— 用户与管理员使用说明书

本系统面向嵌入式软件工程账票自动化审查，当前 **主力支持 SWRA（软件需求分析书）无损解析与业务 Domain Skill 审查**，同时 **100% 兼容原有 SWI（软件结合测试成绩书 + 日志包）审查功能**，并预留 SYSRA / SWAD / SWDD 等未来阶段扩展槽位。

---

## 第一部分：普通工程师日常使用指南（Web 界面）

启动服务后，使用 Chrome / Edge 浏览器访问 `http://127.0.0.1:8890`（或公司服务器地址）。

### 1.1 SWRA 规格书自动审查
1. **选择账票**：在「レビュー実行」页，将 1 份或多份 `.xlsx` / `.xlsm` SWRA 账票拖入虚线框。
2. **确认业务 Domain 多选**：
   - 系统会自动根据文件名关键词预勾选对应的业务 Domain（如文件名含 `メモリ`/`RAM`/`EEPROM` 时自动勾选 `SWRA共通基礎ルール` + `メモリ管理`）。
   - 若该账票跨越多个模块，可直接勾选多个 Domain 叠加生效。
3. **选择执行时机**：
   - **即時実行（通常モード）**：立即开始审查（默认 4 路并发）。
   - **夜間ウィンドウ実行（22:00〜08:00）**：提交大批账票进入夜间队列；夜间窗口内自动提升吞吐并发，早 08:00 自动保存分片断点并暂停，绝不影响白天同事使用模型。
4. **启动与实时查看**：
   - 点击 **「AIレビュー開始」**，页面实时展示分片进度并流式弹出指摘卡片（无需死等整本结束）。
   - 审查过程中即使关闭网页，后台任务仍会继续执行，可随时从「レビュー履歴」重新点开查看实时进度。
5. **下载【管理L5】中日双语 Excel 报告**：
   - 审查完成后，点击 **「【管理L5】日本語版 Excel ダウンロード」** 或 **「中国語版 Excel ダウンロード」** 直接交付。

### 1.2 现场人工甄别与「誤指摘」理由回流（越用越准的关键）
在每条 AI 指摘卡片底部，可点击以下 3 个判定按钮：
- **対応完了**：确认有效并已修改账票。
- **修正不要**：本次不修改，但非 AI 误判。
- **誤指摘**：点击后会弹出输入框，请用一句话填写误判原因（例如：`共通仕様書にて別途定義済み`）。
  - 系统会将该条指摘上下文与您的驳回理由永久记入 SQLite 数据库，管理员下次运行 Skill 增量蒸馏命令时，会自动将其转化为该 Domain 的防误报免责反例。

### 1.3 历史查看、断点续审与一键导出数据库 Excel
切换到顶部 **「レビュー履歴」** 标签页：
- **恢复挂起任务**：对于状态为 `夜間待機中` 或 `一時停止（断点保存済み）` 的任务，点击卡片右上角 **「今すぐ再開」** 即可从已保存的分片断点处继续跑完剩余部分。
- **一键导出全库数据为 `.xlsx`**：点击页面右上角 **「📊 DBデータ出力 (.xlsx)」**，浏览器立即下载包含 3 张工作表的 Excel 文件：
  1. `Sessions`：全部历史审查会话汇总；
  2. `ReviewPoints_Feedback`：全部指摘明细、置信度/投票数、人工状态及「誤指摘」驳回理由；
  3. `SVN_AlignedSamples`：已入库的 SVN 历史三件套对齐样本。
  > 所有文本单元格均已强制锁定为 Excel 纯文本格式 (`@`)，打开时绝不会把 `10-7` 等编号篡改为日期。

### 1.4 SWI 成绩书兼容审查（零退化保留）
- 拖入文件名包含 `SWI` 或 `ソフトウェア結合テスト` 的成绩书 `.xlsx` 时，系统自动切换至 SWI 兼容模式。
- 可为每份成绩书单独挂载对应的日志压缩包（`.zip` / `.7z`）并勾选需要审查的目标 Sheet；若备注提及日志但未上传或压缩包内缺失对应型号日志，系统会自动触发漏传日志硬规则指摘。

---

## 第二部分：管理员与 Domain Leader 知识库炼制手顺（离线 CLI）

本系统采用 **“历史 SVN 三件套对齐入库 → 增量蒸馏生成候选 Skill → 与 Domain Leader 开会评审锁定 → 盲测跑分验收”** 的闭环迭代机制。

### 2.1 步骤一：将 SVN 历史账票与指摘票对齐入库 (`svn_aligner.py`)

准备每个业务 Domain 的 SVN 历史三件套（修改前 SWRA + ReviewRecord + 修改后 SWRA）：

```powershell
# 单份三件套精确差分对齐（离线启发式模式加 --offline-only；去掉则对模糊项启用 LLM 辅助确认）
python -m backend.tools.svn_aligner `
  --domain memory_mgmt `
  --before "D:\svn_history\mem_v1_before.xlsx" `
  --record "D:\svn_history\mem_ReviewRecord.xlsx" `
  --after  "D:\svn_history\mem_v2_after.xlsx" `
  --offline-only
```

- **无修改前版本时的兼容模式**：省略 `--before` 参数，仅传 `--record` 和 `--after`，工具自动切换为双文件锚点退化对齐模式。
- **多账票批量入库模式**：编写清单文件 `batch_manifest.json`：
  ```json
  [
    {
      "domain": "memory_mgmt",
      "before": "D:/svn/doc1_before.xlsx",
      "record": "D:/svn/doc1_record.xlsx",
      "after":  "D:/svn/doc1_after.xlsx"
    },
    {
      "domain": "network_ctrl",
      "record": "D:/svn/net_record.xlsx",
      "after":  "D:/svn/net_after.xlsx"
    }
  ]
  ```
  执行：
  ```powershell
  python -m backend.tools.svn_aligner --manifest batch_manifest.json --offline-only
  ```

### 2.2 步骤二：多账票增量蒸馏生成候选 Domain Skill (`skill_distiller.py`)

将 SQLite 中新入库的 SVN 样本 + Web 端采集的「誤指摘」理由，增量归并进指定 Domain 的知识库：

```powershell
# 1. 默认先生成候选稿 skill.candidate.md，并导出供 Domain Leader 开会评审的溯源对照 Excel
python -m backend.tools.skill_distiller `
  --domain memory_mgmt `
  --export-xlsx "D:\review_meetings\memory_mgmt_rules_lineage.xlsx" `
  --offline-only

# 2. 审阅 skill.candidate.md 确认无误后，加 --apply 正式生效覆盖 skill.md
python -m backend.tools.skill_distiller --domain memory_mgmt --apply --offline-only
```

> [!IMPORTANT]
> **增量合并 3 大内置防线**：
> 1. **软溯源注释**：每条规则标题下方自动写入 `<!-- lineage: sample_ids=[...] | sources=[...] | hit_count=N -->`，方便开会回查 SQLite 原始出处；而在 AI 推理时系统会自动剥离该注释，不消耗上下文 Token，也不依赖原 `.db` 文件。
> 2. **2 席位示例擂台**：多份账票不断追加蒸馏时，同质规则自动合并去重，每条规则严格保留 **最多 2 个 `NG → OK` 正例 + 最多 2 个免责反例**，防止 Prompt 膨胀。
> 3. **`[LOCKED]` 人工保护锁**：与 Domain Leader 开会敲定某条规则后，在 `domain_skills/<domain_id>/skill.md` 的该条规则标题末尾加上 `[LOCKED]`（例如 `### MEM-01 EEPROM瞬断保護 [LOCKED]`），此后无论再增量蒸馏多少份新账票，自动化程序都绝不会改写该条规则的正文定义。

### 2.3 步骤三：新建自定义业务 Domain
只需 3 分钟，无需修改任何 Python 代码：
1. 在 `domain_skills/` 下新建目录，例如 `domain_skills/power_control/`。
2. 新建 `manifest.json`：
   ```json
   {
     "domain_id": "power_control",
     "display_name": "電源・省電力制御",
     "description": "電源シーケンス・スリープ復帰・電圧監視の専門検査",
     "keywords": ["電源", "Power", "Sleep", "低消費", "電圧"],
     "is_default": false,
     "version": "1.0.0"
   }
   ```
3. 手工编写初版 `skill.md`（或用 `svn_aligner.py` + `skill_distiller.py` 自动炼制）。
4. 刷新网页，新 Domain 即自动出现在文件多选框中。

### 2.4 步骤四：留出历史账票做盲测跑分 (`backtest_runner.py`)

从 SVN 留出 1〜2 份未参与蒸馏的“修改前 SWRA”和对应真实人工 ReviewRecord，量化评估 Precision / Recall / F1：

```powershell
# 基线单次扫描跑分
python -m backend.tools.backtest_runner `
  --before "D:\eval\mem_holdout_before.xlsx" `
  --record "D:\eval\mem_holdout_record.xlsx" `
  --domains common_base,memory_mgmt `
  --vote-samples 1 `
  --out "D:\eval\report_baseline.md"

# 开启 N=5 自洽性投票 + Pass-2 Critic 对比跑分（用于分阶段效果汇报）
python -m backend.tools.backtest_runner `
  --before "D:\eval\mem_holdout_before.xlsx" `
  --record "D:\eval\mem_holdout_record.xlsx" `
  --domains common_base,memory_mgmt `
  --vote-samples 5 `
  --enable-critic `
  --out "D:\eval\report_v5_critic.md"
```

---

## 3. 常见问题排查 (FAQ)

| 现象 | 原因与解决方法 |
| :--- | :--- |
| 前端提示 `AIモデルにアクセスできない可能性があります` | 检查 `backend/config.py` 中 `api_base_url` 与 `model_name` 是否与远端 vLLM 服务一致，确认内网连通性。 |
| 某些 SWRA Sheet 没有出指摘 | 确认该 Sheet 在 Excel 中不是隐藏状态（隐藏 Sheet 与隐藏行会被有意跳过），且并非纯流程示意图（`diagram_heavy` 图表页仅检查图内文本）。 |
| Excel 打开导出的编号变成了日期（如 `10月7日`） | 请务必使用本系统内置的「DBデータ出力 (.xlsx)」导出；该接口对所有字符串单元格强制写入 `@` 文本格式，避免 Excel 自动转日期。 |
| 希望快速查看 SQLite 原始表 | 可使用免费绿色软件 **DB Browser for SQLite** 直接打开 `storage/aireview.db`，或直接点击网页「DBデータ出力 (.xlsx)」用 Excel 查看。 |
