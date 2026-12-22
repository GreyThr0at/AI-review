#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Pytest 全局夹具：隔离临时 SQLite 库与工作目录。"""

import os
import sys

import pytest

# 确保项目根目录在 sys.path 中
ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from backend.database import DatabaseManager


@pytest.fixture
def temp_db(tmp_path):
    """提供独立隔离的临时 SQLite WAL 数据库管理器。"""
    db_file = tmp_path / "test_aireview.db"
    return DatabaseManager(str(db_file))
