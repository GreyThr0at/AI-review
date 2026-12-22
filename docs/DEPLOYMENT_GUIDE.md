# AI 账票自动 Review 系统 V2 —— 公司本机运行与服务端部署手顺

本文档面向 **现场推进负责人（Windows 公司电脑本机运行）** 与 **运维/服务器部署同事（Linux 服务器迁移）**，详细说明环境准备、夜间批处理防休眠配置、模型切换（Qwen3-35B → Qwen4-100B）、隐藏演进开关控制及服务端部署接口规范。

---

## 1. 目录资产分类与权限边界

在部署或迁移前，请务必区分“永久资产目录”与“临时缓存目录”：

| 目录路径 | 分类 | 说明与备份策略 |
| :--- | :--- | :--- |
| `domain_skills/` | **永久核心资产（免疫自动清理）** | 各业务 Domain 独立知识库（`manifest.json` + `skill.md` + 可选 `hard_rules.py`），可直接纳入 Git/SVN 版本管理。 |
| `layout_checklists/` | **永久核心资产（免疫自动清理）** | 4 类轻量静态表格版式通用检查清单（状态迁移表、I/O 信号表、条件-动作表、纯文本规格）。 |
| `storage/aireview.db` | **永久核心资产（免疫自动清理）** | SQLite (WAL) 单文件数据库，存有全部审查历史、人工「誤指摘」理由、分片断点及 SVN 对齐样本。**迁移服务器时连同此文件拷贝即可无缝保留数据。** |
| `【管理L5】_AIReviewRecord.xlsx` | 可选官方模板 | 放在项目根目录；若缺失，导出器自动按同等列结构代码生成标准 L5 报告，不会报错阻塞。 |
| `uploads/`、`review_skills/R*` | 临时缓存目录 | 仅这两处受后台清理线程管理（默认清理 30 天前过期临时文件）。 |
| `old/` | V1 历史对照基线 | 只读归档，不参与 V2 运行时加载，部署至生产服务器时可不拷贝。 |

---

## 2. 公司 Windows 电脑本机运行手顺

### 2.1 环境要求与依赖安装
- **操作系统**：Windows 10 / Windows 11
- **Python 版本**：`Python 3.10` 或 `3.11`（推荐 3.11）
- **网络要求**：能访问公司内网 vLLM 接口（默认 `http://10.194.146.71:8000/v1`）

在项目根目录打开 PowerShell，执行：

```powershell
# 1. 创建并激活虚拟环境（推荐）
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 2. 安装全部依赖
pip install -r requirements.txt

# 3. 离线自检（不依赖远端 GPU，验证全部模块 100% 正常）
pytest -v
```

### 2.2 启动服务（默认端口 `8890`）

```powershell
# 启动 FastAPI + Uvicorn 服务（访问 http://127.0.0.1:8890）
uvicorn backend.main:app --host 127.0.0.1 --port 8890
```

> [!TIP]
> 若需要允许同部门同事通过局域网 IP 访问你电脑上的服务，将 `--host 127.0.0.1` 改为 `--host 0.0.0.0`，并在 Windows 防火墙放行 TCP `8890` 端口即可。

### 2.3 夜间批处理（22:00〜08:00）防休眠配置
当计划下班前提交大批 SWRA 账票并选择 **「夜間ウィンドウ実行」** 时，需防止 Windows 电脑合盖或待机导致 Python 进程暂停：

1. 打开 Windows **控制面板 → 电源选项 → 更改计划设置**：
   - 将 **“使计算机进入睡眠状态”**（接通电源）设为 **“从不”**；
   - 关闭显示器可保持 10〜15 分钟（息屏不影响后台任务）。
2. 如笔记本需要合盖，点击 **“选择关闭盖子的功能”** → 接通电源时设为 **“不采取任何操作”**。
3. **意外断电/重启恢复保障**：每完成 1 个分片都会即时写入 `storage/aireview.db` 的 `chunk_checkpoints` 表；次日重开机启动 `uvicorn` 后，在网页「レビュー履歴」中找到未完成任务点击 **「今すぐ再開」**，已跑完的分片自动跳过，不会重复消耗算力。

---

## 3. 模型配置切换与并发降级保护 (`backend/config.py`)

所有模型连接地址、上下文容量、分片大小与并发限流均收敛于 `backend/config.py` 的 `MODEL_PROFILES` 中，**切换模型无需修改任何业务代码**。

### 3.1 现网 35B 模型 → 未来 Qwen4 / 100B (256K) 一键切换
只需设置环境变量 `AIREVIEW_MODEL_PROFILE`（或修改 `backend/config.py` 中的 `ACTIVE_MODEL_PROFILE`）：

```powershell
# 切换为未来 Qwen4 256K 配置档（自动放宽分片至 150,000 字符、启用 json_schema 与整表 Prefix Cache）
$env:AIREVIEW_MODEL_PROFILE = "qwen4_100b_256k"
$env:AIREVIEW_QWEN4_API_BASE_URL = "http://10.194.146.71:8000/v1"
$env:AIREVIEW_QWEN4_MODEL_NAME = "/home/ubuntu/data/Qwen4-100B-FP8"
uvicorn backend.main:app --host 0.0.0.0 --port 8890
```

### 3.2 夜间 16 ↔ 4 自适应并发保护机制
- **白天 / 即时模式**：固定 `day_concurrency = 4`，避免占用其他同事的交互式调用带宽。
- **夜间时间窗 (`22:00` 〜 `08:00`, CST)**：允许最高并发 `night_max_concurrency = 16`。
- **拥塞自动退让**：当监控到单路生成速度跌破基准的 `45%`（`baseline_tokens_per_sec * degrade_tps_ratio`），或远端 vLLM 返回 HTTP `429` / 超时，系统立即自动降级回 `degraded_concurrency = 4` 并锁定冷却 `cooldown_seconds = 600` 秒；600 秒后若速度恢复再自动尝试切回 16 并发。
- **早 08:00 优雅暂停**：若任务为 `night_window` 模式，到达 `08:00` 时在当前分片结束后自动保存断点进入 `paused_window`，绝不强占白天算力。

---

## 4. 分阶段汇报隐藏特性开关（仅后端配置，前端不渲染）

以下 3 个精度增强开关严格遵循保密与分阶段汇报原则，**仅通过 `backend/config.py` 或环境变量控制**，普通网页端绝不显示：

| 环境变量名 | `config.py` 常量名 | 默认值 | 推荐分阶段解锁策略 |
| :--- | :--- | :--- | :--- |
| `AIREVIEW_ENABLE_CROSS_ROW_PASS` | `ENABLE_CROSS_ROW_PASS` | `true` | 阶段一（基础闭环）：默认开启长表「抽骨架」宏观跨行一致性专审，解决大表切分跨行漏检。 |
| `AIREVIEW_VOTE_SAMPLES` | `VOTE_SAMPLES` | `1` | 阶段二（夜间算力抗幻觉汇报）：设为 `5` 启动 N=5 自洽性投票（自动切温度 `VOTE_TEMPERATURE=0.6`，丢弃 `1/5` 孤立幻觉，标记 `2/5` 为低置信度 `【要確認・低確信(2/5)】`，`3~5/5` 分级置信度）。 |
| `AIREVIEW_ENABLE_CRITIC_PASS` | `ENABLE_CRITIC_PASS` | `false` | 阶段三（终极降误报汇报）：设为 `true` 开启 Pass-2 反方工程师挑刺复核（按 `CRITIC_MIN_SCORE=4` 过滤过度解读误报，并与跨位置重复指摘自动合并）。 |

### 其他可调环境变量一览
- `AIREVIEW_SERVER_PORT`：服务监听端口（默认 `8890`）
- `AIREVIEW_API_BASE_URL` / `AIREVIEW_API_KEY` / `AIREVIEW_MODEL_NAME`：默认档 vLLM 地址、Key 与模型名
- `AIREVIEW_THINKING_ENABLED`：思考模式默认值（`true` / `false`）
- `AIREVIEW_VOTE_TEMPERATURE`：多轮投票采样温度（默认 `0.6`）
- `AIREVIEW_VOTE_MIN_KEEP`：投票最低保留票数（默认 `2`）
- `AIREVIEW_CRITIC_MIN_SCORE`：Critic 保留最低分（默认 `4`）
- `AIREVIEW_DEFAULT_SCHEDULE_MODE`：前端默认调度模式（`immediate` / `night_window`）
- `AIREVIEW_NIGHT_WINDOW_START` / `AIREVIEW_NIGHT_WINDOW_END`：夜间时间窗起止时刻（默认 `22:00` / `08:00`）
- `AIREVIEW_CLEANUP_MAX_AGE_DAYS` / `AIREVIEW_CLEANUP_INTERVAL_HOURS`：临时目录清理周期（默认 `30` 天 / `24` 小时）

---

## 5. Linux 服务器迁移与运维部署接口（供运维同事参考）

本系统已为服务器常驻运行预留完整标准接口，迁移时无需改代码：

1. **进程入口**：标准 ASGI 应用 `backend.main:app`（或工厂函数 `backend.main:create_app()`）。
2. **推荐运行模式**：由于内存态 SSE 队列与 SQLite 写锁特性，**Uvicorn 固定使用 `--workers 1`**（高并发吞吐由内部 `ThreadPoolExecutor` + `RateController` 的 4〜16 路并发 LLM 请求驱动）。
3. **systemd 服务示例 (`/etc/systemd/system/aireview-v2.service`)**：

```ini
[Unit]
Description=AI Document Review System V2 (SWRA/SWI)
After=network.target

[Service]
Type=simple
User=ubuntu
WorkingDirectory=/opt/ai-review
Environment="AIREVIEW_MODEL_PROFILE=qwen3_35b_a3b_64k"
Environment="AIREVIEW_API_BASE_URL=http://10.194.146.71:8000/v1"
Environment="AIREVIEW_SERVER_PORT=8890"
ExecStart=/opt/ai-review/.venv/bin/uvicorn backend.main:app --host 0.0.0.0 --port 8890 --workers 1
Restart=always
RestartSec=5

[Install]
WantedBy=multi-user.target
```

4. **Nginx 反向代理 SSE 关键配置**（防止流式进度被缓冲截断）：

```nginx
location / {
    proxy_pass http://127.0.0.1:8890;
    proxy_http_version 1.1;
    proxy_set_header Host $host;
    proxy_set_header Connection "";
    proxy_buffering off;          # 必须关闭，确保 SSE /api/review-stream/* 实时推送
    proxy_cache off;
    proxy_read_timeout 3600s;     # 适配长账票 SSE 连接
    client_max_body_size 200m;    # 支持上传大型 SWI 日志压缩包
}
```

5. **健康检查与全库备份**：
   - 健康检查接口：`GET /api/domains` 返回 HTTP `200` 即表示服务、插件注册表与 Domain Skill 资产加载正常。
   - 数据备份：定期备份 `storage/aireview.db` 与 `domain_skills/` 即可（因开启 SQLite WAL 模式，建议优先用 `sqlite3 storage/aireview.db ".backup backup.db"` 或通过 `GET /api/export-db-xlsx` 导出全表存档）。
