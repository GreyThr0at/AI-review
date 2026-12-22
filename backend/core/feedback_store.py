#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
审查会话永久存储、人工「誤指摘 + 驳回理由」反例池以及一键导出全库纯文本 .xlsx 服务。
替代旧版 data/reviews.json，彻底避免 30 天误删与并发写坏风险。
"""

import json
import os
from typing import Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from backend.config import UPLOAD_DIR, now_cst
from backend.contracts import PointOutItem, ReviewSession, ReviewStatus
from backend.database import DatabaseManager


class FeedbackStore:
    """基于 review_sessions 与 review_points 表的持久化反馈与会话存储。"""

    def __init__(self, db: DatabaseManager):
        self.db = db

    def save_session(
        self,
        session: ReviewSession,
        chunk_snapshots: Optional[Dict[str, str]] = None,
    ) -> None:
        """保存单个审查会话及其全部指摘明细。"""
        ts = now_cst().isoformat()
        snapshots = chunk_snapshots or {}
        source_file = session.files[0] if session.files else ""
        with self.db.transaction() as conn:
            conn.execute(
                """
                INSERT INTO review_sessions (
                    session_id, review_number, skill_review_number, domain_ids_json,
                    files_json, record_excel_filename, record_excel_filename_cn, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(session_id) DO UPDATE SET
                    review_number = excluded.review_number,
                    skill_review_number = excluded.skill_review_number,
                    domain_ids_json = excluded.domain_ids_json,
                    files_json = excluded.files_json,
                    record_excel_filename = excluded.record_excel_filename,
                    record_excel_filename_cn = excluded.record_excel_filename_cn
                """,
                (
                    session.id,
                    session.review_number or "",
                    session.skill_review_number,
                    json.dumps(session.domain_ids, ensure_ascii=False),
                    json.dumps(session.files, ensure_ascii=False),
                    session.record_excel_filename,
                    session.record_excel_filename_cn,
                    session.created_at,
                ),
            )
            conn.execute("DELETE FROM review_points WHERE session_id = ?", (session.id,))
            for p in session.points:
                snap = snapshots.get(p.source_chunk_id or "", "")
                conn.execute(
                    """
                    INSERT INTO review_points (
                        point_id, session_id, source_file, sheet_name, source_chunk_id,
                        category, severity, location, description, suggestion,
                        confidence, vote_count, rule_ref, pass_stage, status,
                        reject_reason, chunk_context_snapshot, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        p.id,
                        session.id,
                        source_file,
                        p.sheet_name,
                        p.source_chunk_id,
                        p.category,
                        p.severity,
                        p.location,
                        p.description,
                        p.suggestion,
                        p.confidence,
                        p.vote_count,
                        p.rule_ref,
                        p.pass_stage,
                        p.status.value,
                        p.reject_reason,
                        snap,
                        ts,
                    ),
                )

    def get_session(self, session_id: str) -> Optional[ReviewSession]:
        with self.db.transaction() as conn:
            srow = conn.execute(
                "SELECT * FROM review_sessions WHERE session_id = ?",
                (session_id,),
            ).fetchone()
            if srow is None:
                return None
            prows = conn.execute(
                "SELECT * FROM review_points WHERE session_id = ? ORDER BY rowid ASC",
                (session_id,),
            ).fetchall()
        return self._build_session(srow, prows)

    def get_all_sessions(self) -> Dict[str, ReviewSession]:
        with self.db.transaction() as conn:
            srows = conn.execute(
                "SELECT * FROM review_sessions ORDER BY created_at DESC"
            ).fetchall()
            prows = conn.execute(
                "SELECT * FROM review_points ORDER BY rowid ASC"
            ).fetchall()
        points_by_session: Dict[str, list] = {}
        for pr in prows:
            points_by_session.setdefault(pr["session_id"], []).append(pr)
        result: Dict[str, ReviewSession] = {}
        for sr in srows:
            sid = sr["session_id"]
            result[sid] = self._build_session(sr, points_by_session.get(sid, []))
        return result

    def update_point_status(
        self,
        session_id: str,
        point_id: str,
        new_status: ReviewStatus,
        reject_reason: Optional[str] = None,
    ) -> Optional[PointOutItem]:
        ts = now_cst().isoformat()
        with self.db.transaction() as conn:
            row = conn.execute(
                "SELECT * FROM review_points WHERE session_id = ? AND point_id = ?",
                (session_id, point_id),
            ).fetchone()
            if row is None:
                return None
            final_reason = reject_reason if reject_reason is not None else row["reject_reason"]
            if new_status != ReviewStatus.incorrect and reject_reason is None:
                final_reason = None
            conn.execute(
                """
                UPDATE review_points
                SET status = ?, reject_reason = ?, updated_at = ?
                WHERE session_id = ? AND point_id = ?
                """,
                (new_status.value, final_reason, ts, session_id, point_id),
            )
            updated = conn.execute(
                "SELECT * FROM review_points WHERE session_id = ? AND point_id = ?",
                (session_id, point_id),
            ).fetchone()
        return self._row_to_point(updated)

    def delete_session(self, session_id: str) -> bool:
        with self.db.transaction() as conn:
            cur = conn.execute("DELETE FROM review_sessions WHERE session_id = ?", (session_id,))
            return cur.rowcount > 0

    def get_rejected_feedback_examples(
        self,
        domain_id: Optional[str] = None,
        limit: int = 20,
    ) -> List[Dict[str, str]]:
        """获取线上被人工标记为「誤指摘」的历史反例（供 DomainSkillProvider 与蒸馏器注入防误报）。"""
        with self.db.transaction() as conn:
            rows = conn.execute(
                """
                SELECT rp.point_id, rp.source_file, rp.location, rp.category,
                       rp.description, rp.reject_reason, rp.chunk_context_snapshot,
                       rp.rule_ref, rs.domain_ids_json
                FROM review_points rp
                JOIN review_sessions rs ON rp.session_id = rs.session_id
                WHERE rp.status = ?
                ORDER BY rp.updated_at DESC
                """,
                (ReviewStatus.incorrect.value,),
            ).fetchall()
        results: List[Dict[str, str]] = []
        for r in rows:
            rule_ref = (r["rule_ref"] or "").strip()
            domains = json.loads(r["domain_ids_json"] or "[]")
            if domain_id:
                # 若指摘已明确标注归属 Domain（如 memory_mgmt#MEM-01），严格归属该 Domain，防止专业域误报污染 common_base
                if "#" in rule_ref:
                    ref_dom = rule_ref.split("#", 1)[0].strip()
                    if ref_dom and ref_dom != domain_id:
                        continue
                elif domains:
                    if domain_id not in domains:
                        continue
                    # 未标注具体 rule_ref 且会话挂载了专业 Domain 时，优先归入专业 Domain 而非全会话共有的 common_base
                    non_base = [d for d in domains if d != "common_base"]
                    if domain_id == "common_base" and non_base:
                        continue
            results.append(
                {
                    "point_id": r["point_id"],
                    "source_file": r["source_file"],
                    "location": r["location"],
                    "category": r["category"],
                    "description": r["description"],
                    "reject_reason": r["reject_reason"] or "（人間レビューにより誤指摘と判定）",
                    "context_snapshot": (r["chunk_context_snapshot"] or "")[:500],
                }
            )
            if len(results) >= limit:
                break
        return results

    def export_database_to_xlsx(self, output_dir: str = UPLOAD_DIR) -> str:
        """
        将 SQLite 主表导出为 3 张工作表的标准 Excel 文件。
        所有数据单元格强制设置 number_format = '@' 纯文本格式，彻底防止 '10-7' 被 Excel 篡改为日期。
        """
        os.makedirs(output_dir, exist_ok=True)
        ts_str = now_cst().strftime("%Y%m%d_%H%M%S")
        filename = f"AIReview_DB_Export_{ts_str}.xlsx"
        output_path = os.path.join(output_dir, filename)

        wb = openpyxl.Workbook()
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
        text_align = Alignment(vertical="top", wrap_text=True)

        def _populate_sheet(ws, headers: List[str], rows_data: List[List[str]]) -> None:
            for col_idx, h in enumerate(headers, start=1):
                c = ws.cell(row=1, column=col_idx, value=h)
                c.font = header_font
                c.fill = header_fill
                c.number_format = "@"
                c.alignment = text_align
            for row_idx, rvals in enumerate(rows_data, start=2):
                for col_idx, val in enumerate(rvals, start=1):
                    c = ws.cell(row=row_idx, column=col_idx, value="" if val is None else str(val))
                    c.number_format = "@"
                    c.alignment = text_align
            ws.freeze_panes = "A2"

        with self.db.transaction() as conn:
            sessions = conn.execute("SELECT * FROM review_sessions ORDER BY created_at DESC").fetchall()
            points = conn.execute("SELECT * FROM review_points ORDER BY updated_at DESC").fetchall()
            samples = conn.execute("SELECT * FROM svn_aligned_samples ORDER BY created_at DESC").fetchall()

        ws_sessions = wb.active
        ws_sessions.title = "Sessions"
        _populate_sheet(
            ws_sessions,
            [
                "session_id",
                "review_number",
                "skill_review_number",
                "domain_ids_json",
                "files_json",
                "record_excel_filename",
                "record_excel_filename_cn",
                "created_at",
            ],
            [
                [
                    r["session_id"],
                    r["review_number"],
                    r["skill_review_number"],
                    r["domain_ids_json"],
                    r["files_json"],
                    r["record_excel_filename"],
                    r["record_excel_filename_cn"],
                    r["created_at"],
                ]
                for r in sessions
            ],
        )

        ws_points = wb.create_sheet(title="ReviewPoints_Feedback")
        _populate_sheet(
            ws_points,
            [
                "point_id",
                "session_id",
                "source_file",
                "sheet_name",
                "location",
                "category",
                "severity",
                "description",
                "suggestion",
                "confidence",
                "vote_count",
                "rule_ref",
                "pass_stage",
                "status",
                "reject_reason",
                "updated_at",
            ],
            [
                [
                    r["point_id"],
                    r["session_id"],
                    r["source_file"],
                    r["sheet_name"],
                    r["location"],
                    r["category"],
                    r["severity"],
                    r["description"],
                    r["suggestion"],
                    r["confidence"],
                    r["vote_count"],
                    r["rule_ref"],
                    r["pass_stage"],
                    r["status"],
                    r["reject_reason"],
                    r["updated_at"],
                ]
                for r in points
            ],
        )

        ws_samples = wb.create_sheet(title="SVN_AlignedSamples")
        _populate_sheet(
            ws_samples,
            [
                "sample_id",
                "domain_id",
                "doc_name",
                "sheet_name",
                "coord_range",
                "layout_type",
                "observation",
                "cause_category",
                "countermeasure",
                "is_rejected_by_dev",
                "check_scope",
                "match_confidence",
                "diff_summary",
                "atomic_rule_json",
                "before_html",
                "after_html",
                "created_at",
            ],
            [
                [
                    r["sample_id"],
                    r["domain_id"],
                    r["doc_name"],
                    r["sheet_name"],
                    r["coord_range"],
                    r["layout_type"],
                    r["observation"],
                    r["cause_category"],
                    r["countermeasure"],
                    r["is_rejected_by_dev"],
                    r["check_scope"],
                    r["match_confidence"],
                    r["diff_summary"],
                    r["atomic_rule_json"],
                    r["before_html"],
                    r["after_html"],
                    r["created_at"],
                ]
                for r in samples
            ],
        )

        wb.save(output_path)
        wb.close()
        return output_path

    @staticmethod
    def _row_to_point(row) -> PointOutItem:
        return PointOutItem(
            id=row["point_id"],
            category=row["category"],
            severity=row["severity"],
            location=row["location"],
            description=row["description"],
            suggestion=row["suggestion"],
            status=ReviewStatus(row["status"]),
            confidence=float(row["confidence"]),
            vote_count=int(row["vote_count"]),
            rule_ref=row["rule_ref"],
            reject_reason=row["reject_reason"],
            source_chunk_id=row["source_chunk_id"],
            sheet_name=row["sheet_name"],
            pass_stage=row["pass_stage"],
        )

    def _build_session(self, srow, prows) -> ReviewSession:
        return ReviewSession(
            id=srow["session_id"],
            created_at=srow["created_at"],
            files=json.loads(srow["files_json"] or "[]"),
            points=[self._row_to_point(pr) for pr in prows],
            record_excel_filename=srow["record_excel_filename"],
            record_excel_filename_cn=srow["record_excel_filename_cn"],
            skill_review_number=srow["skill_review_number"],
            review_number=srow["review_number"],
            domain_ids=json.loads(srow["domain_ids_json"] or "[]"),
        )
