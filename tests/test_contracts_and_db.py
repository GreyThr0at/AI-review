#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""T01 ~ T04 验收测试：核心契约、SQLite WAL 持久化、全库纯文本 xlsx 导出与清理白名单保护。"""

import os
import time
import uuid

import openpyxl
import pytest

from backend.config import DOMAIN_SKILLS_DIR, LAYOUT_CHECKLISTS_DIR, STORAGE_DIR
from backend.contracts import (
    PointOutItem,
    ReviewSession,
    ReviewStatus,
)
from backend.core.checkpoint_store import CheckpointStore
from backend.core.cleanup_manager import (
    cleanup_temp_review_skills,
    cleanup_uploads,
    validate_cleanup_target,
)
from backend.core.feedback_store import FeedbackStore
from backend.database import DatabaseManager
from backend.exceptions import CleanupForbiddenPathError


def test_sqlite_feedback_store_and_text_xlsx_export(temp_db, tmp_path):
    store = FeedbackStore(temp_db)
    pid = str(uuid.uuid4())
    sid = str(uuid.uuid4())

    session = ReviewSession(
        id=sid,
        files=["指令調停部_SWRA.xlsx"],
        review_number="R20261222_000001_aaaa",
        domain_ids=["common_base", "memory_mgmt"],
        points=[
            PointOutItem(
                id=pid,
                category="要件定義の不備・Inadequate Requirement Definition",
                severity="高",
                location="10-7",
                description="タイムアウト値が未記載",
                suggestion="具体的なms値を追記してください",
                confidence=0.8,
                vote_count=4,
                rule_ref="memory_mgmt#R1",
                source_chunk_id="chunk_01",
                sheet_name="2.状態遷移",
            )
        ],
    )
    store.save_session(session, chunk_snapshots={"chunk_01": "<tr r='10'><td c='B10'>10-7</td></tr>"})

    updated = store.update_point_status(
        sid,
        pid,
        ReviewStatus.incorrect,
        reject_reason="別シート共通定数で定義済み",
    )
    assert updated is not None
    assert updated.status == ReviewStatus.incorrect
    assert updated.reject_reason == "別シート共通定数で定義済み"

    # 重连 SQLite 验证持久化
    reloaded_store = FeedbackStore(DatabaseManager(temp_db.db_path))
    reloaded_session = reloaded_store.get_session(sid)
    assert reloaded_session is not None
    assert reloaded_session.domain_ids == ["common_base", "memory_mgmt"]
    assert reloaded_session.points[0].reject_reason == "別シート共通定数で定義済み"
    assert reloaded_session.points[0].vote_count == 4

    negatives = reloaded_store.get_rejected_feedback_examples(domain_id="memory_mgmt")
    assert len(negatives) == 1
    assert negatives[0]["reject_reason"] == "別シート共通定数で定義済み"

    # 导出全库 .xlsx 验证 3 张表存在且 '10-7' 保持纯文本格式 '@'
    xlsx_path = reloaded_store.export_database_to_xlsx(output_dir=str(tmp_path))
    assert os.path.exists(xlsx_path)
    wb = openpyxl.load_workbook(xlsx_path)
    try:
        assert wb.sheetnames == ["Sessions", "ReviewPoints_Feedback", "SVN_AlignedSamples"]
        ws_pts = wb["ReviewPoints_Feedback"]
        location_cell = ws_pts.cell(row=2, column=5)
        assert location_cell.value == "10-7"
        assert location_cell.number_format == "@"
    finally:
        wb.close()


def test_checkpoint_store_persists_across_restart(temp_db):
    cp = CheckpointStore(temp_db)
    cp.upsert_task(
        review_id="rev-001",
        review_number="R20261222_000002_bbbb",
        status="paused_window",
        schedule_mode="night_window",
        thinking_enabled=True,
        payload={"filenames": ["a.xlsx"]},
        total_steps=10,
        completed_steps=4,
    )
    pt = PointOutItem(
        id="pt-1",
        category="記述ミス・Miswriting",
        severity="低",
        location="Sheet1 B5",
        description="誤字あり",
        suggestion="修正",
    )
    cp.upsert_chunk_result("rev-001", 0, "chunk_1", "pass1", "done", [pt])

    # 模拟进程重启后重新读取
    cp2 = CheckpointStore(DatabaseManager(temp_db.db_path))
    task = cp2.get_task("rev-001")
    assert task is not None
    assert task["status"] == "paused_window"
    assert task["completed_steps"] == 4

    done_map = cp2.get_completed_chunks("rev-001", 0, "pass1")
    assert "chunk_1" in done_map
    assert len(done_map["chunk_1"]) == 1
    assert done_map["chunk_1"][0].id == "pt-1"


def test_cleanup_whitelist_blocks_core_assets_and_cleans_expired_uploads(tmp_path):
    # 1. 受保护核心资产路径必须抛出 CleanupForbiddenPathError
    for protected in (DOMAIN_SKILLS_DIR, LAYOUT_CHECKLISTS_DIR, STORAGE_DIR):
        with pytest.raises(CleanupForbiddenPathError):
            validate_cleanup_target(protected)
        with pytest.raises(CleanupForbiddenPathError):
            validate_cleanup_target(os.path.join(protected, "subfile.md"))

    # 2. 模拟过期 31 天的 uploads 文件被正确清理，新文件保留
    fake_uploads = tmp_path / "uploads"
    fake_uploads.mkdir()
    old_file = fake_uploads / "expired.xlsx"
    new_file = fake_uploads / "fresh.xlsx"
    old_file.write_bytes(b"old")
    new_file.write_bytes(b"new")

    expired_ts = time.time() - 31 * 24 * 3600
    os.utime(old_file, (expired_ts, expired_ts))

    # 模拟按子目录隔离存储的过期批次文件与活跃批次文件
    old_sub = fake_uploads / "R20250101_000000_sub1"
    old_sub.mkdir()
    old_sub_file = old_sub / "【管理L5】expired_AIReviewRecord.xlsx"
    old_sub_file.write_bytes(b"old_l5")
    os.utime(old_sub_file, (expired_ts, expired_ts))

    fresh_sub = fake_uploads / "R20261222_000000_sub2"
    fresh_sub.mkdir()
    fresh_sub_file = fresh_sub / "【管理L5】fresh_AIReviewRecord.xlsx"
    fresh_sub_file.write_bytes(b"fresh_l5")

    res = cleanup_uploads(
        max_age_days=30,
        upload_dir=str(fake_uploads),
        allowed_roots=[str(fake_uploads)],
    )
    assert res["deleted"] == 2
    assert not old_file.exists()
    assert not old_sub_file.exists()
    assert not old_sub.exists()  # 空过期子目录已自动回收
    assert new_file.exists()
    assert fresh_sub_file.exists()

    # 3. 模拟 review_skills 下仅清理 R* 过期批次，非 R* 目录不动
    fake_rs = tmp_path / "review_skills"
    fake_rs.mkdir()
    old_batch = fake_rs / "R20250101_000000_abcd"
    old_batch.mkdir()
    keep_dir = fake_rs / "custom_keep"
    keep_dir.mkdir()
    os.utime(old_batch, (expired_ts, expired_ts))
    os.utime(keep_dir, (expired_ts, expired_ts))

    res_s = cleanup_temp_review_skills(
        max_age_days=30,
        review_skills_dir=str(fake_rs),
        allowed_roots=[str(fake_rs)],
    )
    assert res_s["batches_deleted"] == 1
    assert not old_batch.exists()
    assert keep_dir.exists()
