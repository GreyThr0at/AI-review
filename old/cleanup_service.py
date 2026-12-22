#定时清理服务：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
自動クリーンアップサービス：
サーバーのディスク容量が限られているため、保存期間（デフォルト30日）を超えた
ファイルを定期的に自動削除する。

クリーンアップ対象：
1. uploads/ ディレクトリ内の全ファイル
   - アップロードされた帳票Excel/CSV
   - ログzip/7z（SWIレビュー用）
   - 生成されたAIReviewRecord xlsx
2. data/reviews.json 内の古いレビューセッション記録
3. メモリ上の古い完了reviewタスク（review_tasks）
4. SKILL_DIR 内の保存期間超過スキルセットバッチ（レビュー番号ディレクトリ）
   - 旧バックアップディレクトリ（review_skills_backup）も対象

実行タイミング：
- サーバー起動時に1回
- その後CLEANUP_INTERVAL_HOURS（デフォルト24時間）ごと

注意:
- ファイルの削除判定はmtime（最終更新時刻=アップロード/生成時刻）で行う
- 実行中タスクが参照するファイルは直近にアップロードされたものなので
  mtimeが新しく、削除対象にならない（安全）
- 削除に失敗したファイル（ロック中など）はエラーログを出してスキップし、
  次回のクリーンアップで再試行される
"""

import os
import shutil
import time
import logging
import threading
from datetime import datetime, timedelta
from typing import Dict, Optional

from config import UPLOAD_DIR, SKILL_DIR, CLEANUP_MAX_AGE_DAYS, CLEANUP_INTERVAL_HOURS, CST, now_cst

logger = logging.getLogger(__name__)

# クリーンアップスレッドの停止フラグ（プロセス終了時にdaemonスレッドごと消えるため実質未使用）
_stop_event = threading.Event()


def _parse_created_at(created_at: Optional[str]) -> Optional[datetime]:
    """セッション/タスクのcreated_at文字列（ISO形式）をdatetimeに変換"""
    if not created_at:
        return None
    try:
        dt = datetime.fromisoformat(created_at)
    except (ValueError, TypeError):
        return None
    # 旧データはタイムゾーン無し（サーバーローカル）なので東八区として扱う
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=CST)
    return dt


def cleanup_uploads(max_age_days: int = CLEANUP_MAX_AGE_DAYS) -> Dict[str, int]:
    """
    uploads/ディレクトリ内の保存期間超過ファイルを削除する

    Returns:
        {"deleted": 削除ファイル数, "failed": 削除失敗数, "bytes": 解放されたバイト数}
    """
    result = {"deleted": 0, "failed": 0, "bytes": 0}
    if not os.path.isdir(UPLOAD_DIR):
        return result

    cutoff = time.time() - max_age_days * 24 * 3600
    for name in os.listdir(UPLOAD_DIR):
        # 隠しファイル（.gitkeep等）は対象外
        if name.startswith('.'):
            continue
        path = os.path.join(UPLOAD_DIR, name)
        if not os.path.isfile(path):
            continue
        try:
            if os.path.getmtime(path) < cutoff:
                size = os.path.getsize(path)
                os.remove(path)
                result["deleted"] += 1
                result["bytes"] += size
                logger.info(f"クリーンアップ: 期限切れファイル削除 {name} ({size} bytes, {max_age_days}日超過)")
        except OSError as e:
            result["failed"] += 1
            logger.warning(f"クリーンアップ: ファイル削除失敗 {name}: {e}")
    return result


def cleanup_sessions(storage_service, max_age_days: int = CLEANUP_MAX_AGE_DAYS) -> int:
    """
    reviews.json内の保存期間超過レビューセッションを削除する

    Args:
        storage_service: StorageServiceインスタンス
        max_age_days: 保存期間（日）

    Returns:
        削除したセッション数
    """
    cutoff = now_cst() - timedelta(days=max_age_days)
    expired_ids = []
    with storage_service._lock:
        for session_id, session in storage_service.sessions.items():
            created = _parse_created_at(getattr(session, 'created_at', None))
            # created_atが解析不能な古いレコードも期限切れとみなす
            if created is None or created < cutoff:
                expired_ids.append(session_id)
        for session_id in expired_ids:
            del storage_service.sessions[session_id]
        if expired_ids:
            storage_service._save_data()
    if expired_ids:
        logger.info(f"クリーンアップ: 期限切れレビューセッション {len(expired_ids)}件を削除")
    return len(expired_ids)


def cleanup_review_tasks(review_tasks: Dict[str, Dict],
                         max_age_days: int = CLEANUP_MAX_AGE_DAYS) -> int:
    """
    メモリ上の保存期間超過reviewタスクを削除する
    （実行中/待機中のタスクは対象外）

    Args:
        review_tasks: main.pyのreview_tasks辞書
        max_age_days: 保存期間（日）

    Returns:
        削除したタスク数
    """
    cutoff = now_cst() - timedelta(days=max_age_days)
    expired_ids = [
        rid for rid, t in review_tasks.items()
        if t.get("status") in ("completed", "error", "cancelled")
        and (_parse_created_at(t.get("created_at")) or datetime.min.replace(tzinfo=CST)) < cutoff
    ]
    for rid in expired_ids:
        review_tasks.pop(rid, None)
    if expired_ids:
        logger.info(f"クリーンアップ: 期限切れreviewタスク {len(expired_ids)}件を削除")
    return len(expired_ids)


def cleanup_skills(max_age_days: int = CLEANUP_MAX_AGE_DAYS) -> Dict[str, int]:
    """
    SKILL_DIR内の保存期間超過スキルセットバッチ（レビュー番号ディレクトリ）を削除する
    旧バックアップディレクトリ（review_skills_backup/<タイムスタンプ>）も対象

    Returns:
        {"batches_deleted": 削除バッチ数, "failed": 削除失敗数}
    """
    result = {"batches_deleted": 0, "failed": 0}
    cutoff = time.time() - max_age_days * 24 * 3600

    # レビュー番号バッチ（SKILL_DIR/R...）と旧バックアップサブディレクトリを対象
    target_roots = []
    if os.path.isdir(SKILL_DIR):
        target_roots.append(SKILL_DIR)
    legacy_backup_root = os.path.join(os.path.dirname(SKILL_DIR.rstrip('\\/')), "review_skills_backup")
    if os.path.isdir(legacy_backup_root):
        target_roots.append(legacy_backup_root)

    for root in target_roots:
        try:
            entries = os.listdir(root)
        except OSError as e:
            logger.warning(f"クリーンアップ: ディレクトリ読み込み失敗 {root}: {e}")
            continue
        for name in entries:
            path = os.path.join(root, name)
            if not os.path.isdir(path):
                continue
            try:
                if os.path.getmtime(path) < cutoff:
                    shutil.rmtree(path)
                    result["batches_deleted"] += 1
                    logger.info(f"クリーンアップ: 期限切れスキルセット削除 {path} ({max_age_days}日超過)")
            except OSError as e:
                result["failed"] += 1
                logger.warning(f"クリーンアップ: スキルセット削除失敗 {path}: {e}")
    return result


def run_cleanup_once(storage_service, review_tasks: Dict[str, Dict],
                     max_age_days: int = CLEANUP_MAX_AGE_DAYS) -> Dict:
    """
    クリーンアップを1回実行する（全対象）

    Returns:
        実行結果サマリー
    """
    logger.info(f"自動クリーンアップ開始（保存期間: {max_age_days}日）")
    try:
        files_result = cleanup_uploads(max_age_days)
    except Exception as e:
        logger.error(f"クリーンアップ（uploads）でエラー: {e}")
        files_result = {"deleted": 0, "failed": 0, "bytes": 0}

    sessions_deleted = 0
    try:
        sessions_deleted = cleanup_sessions(storage_service, max_age_days)
    except Exception as e:
        logger.error(f"クリーンアップ（セッション）でエラー: {e}")

    tasks_deleted = 0
    try:
        tasks_deleted = cleanup_review_tasks(review_tasks, max_age_days)
    except Exception as e:
        logger.error(f"クリーンアップ（reviewタスク）でエラー: {e}")

    skills_result = {"batches_deleted": 0, "failed": 0}
    try:
        skills_result = cleanup_skills(max_age_days)
    except Exception as e:
        logger.error(f"クリーンアップ（スキルセット）でエラー: {e}")

    summary = {
        "files_deleted": files_result["deleted"],
        "files_failed": files_result["failed"],
        "bytes_freed": files_result["bytes"],
        "sessions_deleted": sessions_deleted,
        "tasks_deleted": tasks_deleted,
        "skill_batches_deleted": skills_result["batches_deleted"],
    }
    mb = summary["bytes_freed"] / (1024 * 1024)
    logger.info(
        f"自動クリーンアップ完了: ファイル{summary['files_deleted']}件削除"
        f"（{mb:.1f}MB解放、失敗{summary['files_failed']}件）、"
        f"セッション{sessions_deleted}件、reviewタスク{tasks_deleted}件、"
        f"スキルセット{skills_result['batches_deleted']}バッチ"
    )
    return summary


def start_cleanup_scheduler(storage_service, review_tasks: Dict[str, Dict],
                            max_age_days: int = CLEANUP_MAX_AGE_DAYS,
                            interval_hours: int = CLEANUP_INTERVAL_HOURS):
    """
    クリーンアップの定期実行スレッドを起動する
    （起動直後に1回実行し、その後interval_hoursごとに繰り返す）
    """
    def _worker():
        # 起動直後の初回実行（サーバー起動処理との競合を避けるため少し待つ）
        _stop_event.wait(10)
        while not _stop_event.is_set():
            try:
                run_cleanup_once(storage_service, review_tasks, max_age_days)
            except Exception as e:
                logger.error(f"自動クリーンアップスレッドでエラー: {e}")
            # 次回実行まで待機（停止要求があれば即終了）
            _stop_event.wait(interval_hours * 3600)

    thread = threading.Thread(target=_worker, name="cleanup-scheduler", daemon=True)
    thread.start()
    logger.info(
        f"自動クリーンアップスレッド起動: 保存期間{max_age_days}日、"
        f"実行間隔{interval_hours}時間（起動10秒後に初回実行）"
    )
    return thread