# 全局配置：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
配置文件：API地址、模型名称、提示词等
"""

import os
from datetime import datetime, timedelta, timezone

# ================= タイムゾーン設定 =================
# サーバーのタイムゾーン（GMT等）に依存せず、表示・記録は東八区（Asia/Shanghai）で行う
CST = timezone(timedelta(hours=8), "Asia/Shanghai")


def now_cst() -> datetime:
    """東八区の現在時刻を返す"""
    return datetime.now(CST)


# ================= LLM API 配置 =================
# 注意：MODEL_NAME 必须与 GET /v1/models 返回的 id 完全一致（用短名会404）
API_BASE_URL = "http://10.194.146.71:8000/v1"
API_KEY = "not-needed"
MODEL_NAME = "/home/ubuntu/data/Qwen3___6-35B-A3B-FP8"  # vLLM实际注册的模型ID（Qwen3-35B-A3B-FP8）

# ================= Thinking模式配置 =================
# AI思考模式开关（True=开启thinking，False=关闭thinking直接输出）
# Qwen3系列模型通过 chat_template_kwargs.enable_thinking 控制
THINKING_ENABLED = True

# ================= 並列実行設定 =================
# LLMの同時呼び出し数（skill×chunkのレビュータスクを並列実行して高速化）
# 例: 5 skills × 4 chunks = 20タスク → 4つずつ同時実行
# vLLMサーバーのGPU容量に応じて調整（大きすぎると429/OOMの可能性あり）
MAX_PARALLEL_LLM_CALLS = 4

# ================= 文件存储配置 =================
UPLOAD_DIR = "uploads"
DATA_DIR = "data"
REVIEWS_FILE = "data/reviews.json"

# ================= 自動クリーンアップ設定 =================
# ファイル保存期間（日）。これを超えたアップロード文書・レビュー記録・ログ等を自動削除する
CLEANUP_MAX_AGE_DAYS = 30
# クリーンアップ実行間隔（時間）。起動時にも1回実行される
CLEANUP_INTERVAL_HOURS = 24

# ================= 服务端口配置 =================
SERVER_PORT = 8890

# ================= Skill配置 =================
# review_skills目录路径（项目内。沙箱制限下でも書き込み可能な場所に置くこと）
SKILL_DIR = os.path.abspath(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "review_skills"))

# ================= AIReviewRecord模板配置 =================
# 模板Excel路径
RECORD_TEMPLATE_PATH = os.path.abspath(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "【管理L5】_AIReviewRecord.xlsx"))

# ================= 支持的文件类型 =================
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm", ".csv", ".tsv"}

# ================= 分片review配置 =================
# 每个分片的最大字符长度（防止超出LLM token限制）
# Qwen3-35B-A3B-FP8 context window 64K tokens (max_model_len=65536), 1 token ≈ 3-4 chars for Japanese
# 20000 chars ≈ 5000-7000 tokens, 加上system prompt和output空间，安全范围内
CHUNK_MAX_LENGTH = 20000

# ================= AI指摘提示词 =================
DEFAULT_SYSTEM_PROMPT = """あなたは経験豊富なデータ品質保証エンジニアです。
提供されたExcel/CSVファイルの内容をレビューし、問題を指摘してください。

【出力形式】
必ずJSON配列形式で出力してください。思考プロセスは簡潔にしてください。
```json
[
  {
    "category": "カテゴリ",
    "severity": "重要度（高/中/低）",
    "location": "指摘箇所",
    "description": "指摘内容",
    "suggestion": "修正提案"
  }
]
```

【レビュー観点】
1. データ品質（欠損値、異常値、重複）
2. データ形式（日付形式、数値書式）
3. 計算・論理（数式エラー、矛盾）
4. 構造・設計（シート構成、命名）
5. 可読性（命名規則、整理）
6. セキュリティ（機密データ露出）

【重要】
- 指摘がない場合は [] を出力
- 日本語で記述
- JSONのみを出力、説明文は不要
"""

DEFAULT_USER_PROMPT_TEMPLATE = """以下のExcel/CSVファイルをレビューし、問題をJSON配列で出力してください。

【ファイル内容】:
{excel_content}

JSON配列を出力してください："""