#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SQLite 数据库连接管理、WAL 模式初始化与五表 Schema 迁移。
严格遵循 docs/DESIGN.md 第 2.4 节 DDL 契约。
"""

import os
import sqlite3
import threading
from contextlib import contextmanager
from typing import Iterator

from backend.config import DB_PATH

SCHEMA_DDL = """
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
    check_scope TEXT NOT NULL,
    match_confidence REAL NOT NULL,
    before_html TEXT NOT NULL,
    after_html TEXT NOT NULL,
    diff_summary TEXT NOT NULL,
    atomic_rule_json TEXT,
    created_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_svn_domain ON svn_aligned_samples(domain_id, check_scope);
"""


class DatabaseManager:
    """线程安全的单文件 SQLite (WAL) 管理器。"""

    def __init__(self, db_path: str = DB_PATH):
        self.db_path = os.path.abspath(db_path)
        self._lock = threading.RLock()
        os.makedirs(os.path.dirname(self.db_path), exist_ok=True)
        self.init_schema()

    def connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30.0, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA foreign_keys=ON;")
        conn.execute("PRAGMA synchronous=NORMAL;")
        return conn

    def init_schema(self) -> None:
        with self._lock:
            conn = self.connect()
            try:
                conn.executescript(SCHEMA_DDL)
                conn.commit()
            finally:
                conn.close()

    @contextmanager
    def transaction(self) -> Iterator[sqlite3.Connection]:
        """原子事务上下文管理器，自动提交或回滚。"""
        with self._lock:
            conn = self.connect()
            try:
                yield conn
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                conn.close()
