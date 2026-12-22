#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务与分片级 SQLite 断点续审存取器。
支撑早 8 点优雅挂起 (paused_window)、公司电脑休眠/重启恢复，已跑完的分片永不重复调用 LLM。
"""

import json
from typing import Any, Dict, List, Optional

from backend.config import now_cst
from backend.contracts import PointOutItem
from backend.database import DatabaseManager


class CheckpointStore:
    """基于 task_checkpoints 与 chunk_checkpoints 两张表的断点存取器。"""

    def __init__(self, db: DatabaseManager):
        self.db = db

    def upsert_task(
        self,
        review_id: str,
        review_number: str,
        status: str,
        schedule_mode: str,
        thinking_enabled: bool,
        payload: Dict[str, Any],
        total_steps: int = 0,
        completed_steps: int = 0,
        error_message: Optional[str] = None,
    ) -> None:
        ts = now_cst().isoformat()
        payload_str = json.dumps(payload, ensure_ascii=False)
        with self.db.transaction() as conn:
            conn.execute(
                """
                INSERT INTO task_checkpoints (
                    review_id, review_number, status, schedule_mode, thinking_enabled,
                    payload_json, total_steps, completed_steps, error_message, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(review_id) DO UPDATE SET
                    status = excluded.status,
                    schedule_mode = excluded.schedule_mode,
                    thinking_enabled = excluded.thinking_enabled,
                    payload_json = excluded.payload_json,
                    total_steps = excluded.total_steps,
                    completed_steps = excluded.completed_steps,
                    error_message = excluded.error_message,
                    updated_at = excluded.updated_at
                """,
                (
                    review_id,
                    review_number,
                    status,
                    schedule_mode,
                    1 if thinking_enabled else 0,
                    payload_str,
                    total_steps,
                    completed_steps,
                    error_message,
                    ts,
                    ts,
                ),
            )

    def update_task_status(
        self,
        review_id: str,
        status: str,
        completed_steps: Optional[int] = None,
        total_steps: Optional[int] = None,
        error_message: Optional[str] = None,
        schedule_mode: Optional[str] = None,
    ) -> None:
        ts = now_cst().isoformat()
        sets = ["status = ?", "updated_at = ?"]
        params: List[Any] = [status, ts]
        if completed_steps is not None:
            sets.append("completed_steps = ?")
            params.append(completed_steps)
        if total_steps is not None:
            sets.append("total_steps = ?")
            params.append(total_steps)
        if error_message is not None:
            sets.append("error_message = ?")
            params.append(error_message)
        if schedule_mode is not None:
            sets.append("schedule_mode = ?")
            params.append(schedule_mode)
        params.append(review_id)
        with self.db.transaction() as conn:
            conn.execute(f"UPDATE task_checkpoints SET {', '.join(sets)} WHERE review_id = ?", params)

    def get_task(self, review_id: str) -> Optional[Dict[str, Any]]:
        with self.db.transaction() as conn:
            row = conn.execute(
                "SELECT * FROM task_checkpoints WHERE review_id = ?",
                (review_id,),
            ).fetchone()
            if row is None:
                return None
            return self._row_to_task_dict(row)

    def list_tasks(self, statuses: Optional[List[str]] = None) -> List[Dict[str, Any]]:
        with self.db.transaction() as conn:
            if statuses:
                placeholders = ",".join("?" for _ in statuses)
                rows = conn.execute(
                    f"SELECT * FROM task_checkpoints WHERE status IN ({placeholders}) ORDER BY created_at DESC",
                    statuses,
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM task_checkpoints ORDER BY created_at DESC"
                ).fetchall()
            return [self._row_to_task_dict(r) for r in rows]

    def upsert_chunk_result(
        self,
        review_id: str,
        file_index: int,
        chunk_id: str,
        pass_stage: str,
        status: str,
        points: List[PointOutItem],
        error_message: Optional[str] = None,
    ) -> None:
        ts = now_cst().isoformat()
        points_str = json.dumps([p.model_dump(mode="json") for p in points], ensure_ascii=False)
        with self.db.transaction() as conn:
            conn.execute(
                """
                INSERT INTO chunk_checkpoints (
                    review_id, file_index, chunk_id, pass_stage, status, points_json, error_message, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(review_id, file_index, chunk_id, pass_stage) DO UPDATE SET
                    status = excluded.status,
                    points_json = excluded.points_json,
                    error_message = excluded.error_message,
                    updated_at = excluded.updated_at
                """,
                (review_id, file_index, chunk_id, pass_stage, status, points_str, error_message, ts),
            )

    def get_completed_chunks(
        self,
        review_id: str,
        file_index: int,
        pass_stage: str,
    ) -> Dict[str, List[PointOutItem]]:
        """返回指定任务与阶段下已完成的 {chunk_id: [PointOutItem, ...]} 字典。"""
        with self.db.transaction() as conn:
            rows = conn.execute(
                """
                SELECT chunk_id, points_json FROM chunk_checkpoints
                WHERE review_id = ? AND file_index = ? AND pass_stage = ? AND status = 'done'
                """,
                (review_id, file_index, pass_stage),
            ).fetchall()
        result: Dict[str, List[PointOutItem]] = {}
        for r in rows:
            raw_list = json.loads(r["points_json"] or "[]")
            result[r["chunk_id"]] = [PointOutItem(**item) for item in raw_list]
        return result

    def delete_task(self, review_id: str) -> bool:
        with self.db.transaction() as conn:
            cur = conn.execute("DELETE FROM task_checkpoints WHERE review_id = ?", (review_id,))
            return cur.rowcount > 0

    @staticmethod
    def _row_to_task_dict(row) -> Dict[str, Any]:
        return {
            "review_id": row["review_id"],
            "review_number": row["review_number"],
            "status": row["status"],
            "schedule_mode": row["schedule_mode"],
            "thinking_enabled": bool(row["thinking_enabled"]),
            "payload": json.loads(row["payload_json"] or "{}"),
            "total_steps": row["total_steps"],
            "completed_steps": row["completed_steps"],
            "error_message": row["error_message"],
            "created_at": row["created_at"],
            "updated_at": row["updated_at"],
        }
