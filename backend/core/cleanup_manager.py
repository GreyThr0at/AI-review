#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
物理白名单隔离版定时清理服务。
严格遵循 AGENTS.md 红线 4 与 docs/DESIGN.md 第 1.2 节：
仅允许清理 uploads/ 下的过期文件与 review_skills/R* 临时批次目录；
任何触碰 domain_skills/、layout_checklists/、storage/ 或白名单外路径的操作必须抛出 CleanupForbiddenPathError。
"""

import logging
import os
import shutil
import threading
import time
from typing import Dict, Iterable, Optional

from backend.config import (
    CLEANUP_INTERVAL_HOURS,
    CLEANUP_MAX_AGE_DAYS,
    DOMAIN_SKILLS_DIR,
    LAYOUT_CHECKLISTS_DIR,
    REVIEW_SKILLS_DIR,
    STORAGE_DIR,
    UPLOAD_DIR,
)
from backend.exceptions import CleanupForbiddenPathError

logger = logging.getLogger(__name__)

_stop_event = threading.Event()


def _is_within(child_path: str, parent_dir: str) -> bool:
    child_abs = os.path.abspath(child_path)
    parent_abs = os.path.abspath(parent_dir)
    try:
        return os.path.commonpath([child_abs, parent_abs]) == parent_abs
    except ValueError:
        return False


def validate_cleanup_target(
    target_path: str,
    allowed_roots: Optional[Iterable[str]] = None,
    forbidden_roots: Optional[Iterable[str]] = None,
) -> str:
    """
    强制物理白名单校验：
    1. 若路径落在永久核心资产目录（domain_skills / layout_checklists / storage），立即抛出 CleanupForbiddenPathError；
    2. 仅允许路径落在 uploads/ 或 review_skills/ 白名单内。
    """
    abs_target = os.path.abspath(target_path)
    protected = list(
        forbidden_roots
        if forbidden_roots is not None
        else (DOMAIN_SKILLS_DIR, LAYOUT_CHECKLISTS_DIR, STORAGE_DIR)
    )
    for p_root in protected:
        if _is_within(abs_target, p_root):
            logger.critical("拒绝清理受保护的核心持久化目录: %s", abs_target)
            raise CleanupForbiddenPathError(f"严禁清理永久核心资产路径: {abs_target}")

    whitelist = list(
        allowed_roots
        if allowed_roots is not None
        else (UPLOAD_DIR, REVIEW_SKILLS_DIR)
    )
    if not any(_is_within(abs_target, w_root) for w_root in whitelist):
        logger.critical("拒绝清理非白名单路径: %s", abs_target)
        raise CleanupForbiddenPathError(f"路径不在清理白名单内: {abs_target}")

    return abs_target


def cleanup_uploads(
    max_age_days: int = CLEANUP_MAX_AGE_DAYS,
    upload_dir: str = UPLOAD_DIR,
    allowed_roots: Optional[Iterable[str]] = None,
) -> Dict[str, int]:
    """清理 uploads/（含按审查批次隔离的子目录）内超过保存期限的普通文件，并回收清空后的空子目录。"""
    roots = list(allowed_roots) if allowed_roots is not None else [upload_dir, REVIEW_SKILLS_DIR]
    validated_dir = validate_cleanup_target(upload_dir, allowed_roots=roots)
    result = {"deleted": 0, "failed": 0, "bytes": 0}
    if not os.path.isdir(validated_dir):
        return result

    cutoff = time.time() - max_age_days * 24 * 3600
    for cur_root, dirnames, filenames in os.walk(validated_dir, topdown=False):
        validate_cleanup_target(cur_root, allowed_roots=roots)
        for name in filenames:
            if name.startswith("."):
                continue
            path = validate_cleanup_target(os.path.join(cur_root, name), allowed_roots=roots)
            if os.path.islink(path) or not os.path.isfile(path):
                continue
            try:
                if os.path.getmtime(path) < cutoff:
                    size = os.path.getsize(path)
                    os.remove(path)
                    result["deleted"] += 1
                    result["bytes"] += size
                    logger.info("清理过期上传文件: %s (%d bytes)", path, size)
            except OSError as exc:
                result["failed"] += 1
                logger.warning("清理上传文件失败 %s: %s", path, exc)

        for dname in dirnames:
            if dname.startswith("."):
                continue
            dpath = validate_cleanup_target(os.path.join(cur_root, dname), allowed_roots=roots)
            if os.path.islink(dpath) or not os.path.isdir(dpath):
                continue
            try:
                if not os.listdir(dpath):
                    os.rmdir(dpath)
            except OSError:
                pass
    return result


def cleanup_temp_review_skills(
    max_age_days: int = CLEANUP_MAX_AGE_DAYS,
    review_skills_dir: str = REVIEW_SKILLS_DIR,
    allowed_roots: Optional[Iterable[str]] = None,
) -> Dict[str, int]:
    """仅清理 review_skills/ 下以 'R' 开头的临时生成批次目录，绝不触碰 domain_skills/。"""
    roots = list(allowed_roots) if allowed_roots is not None else [UPLOAD_DIR, review_skills_dir]
    validated_dir = validate_cleanup_target(review_skills_dir, allowed_roots=roots)
    result = {"batches_deleted": 0, "failed": 0}
    if not os.path.isdir(validated_dir):
        return result

    cutoff = time.time() - max_age_days * 24 * 3600
    for name in os.listdir(validated_dir):
        if not name.startswith("R"):
            continue
        path = validate_cleanup_target(os.path.join(validated_dir, name), allowed_roots=roots)
        if not os.path.isdir(path):
            continue
        try:
            if os.path.getmtime(path) < cutoff:
                shutil.rmtree(path)
                result["batches_deleted"] += 1
                logger.info("清理过期临时技能批次: %s", path)
        except OSError as exc:
            result["failed"] += 1
            logger.warning("清理临时技能批次失败 %s: %s", path, exc)
    return result


def run_cleanup_once(
    max_age_days: int = CLEANUP_MAX_AGE_DAYS,
    upload_dir: str = UPLOAD_DIR,
    review_skills_dir: str = REVIEW_SKILLS_DIR,
) -> Dict[str, int]:
    """执行一次白名单范围内的安全清理（绝不清理 SQLite 数据库与 domain_skills）。"""
    files_res = cleanup_uploads(max_age_days=max_age_days, upload_dir=upload_dir)
    skills_res = cleanup_temp_review_skills(
        max_age_days=max_age_days,
        review_skills_dir=review_skills_dir,
    )
    return {
        "files_deleted": files_res["deleted"],
        "files_failed": files_res["failed"],
        "bytes_freed": files_res["bytes"],
        "skill_batches_deleted": skills_res["batches_deleted"],
        "skill_batches_failed": skills_res["failed"],
    }


def start_cleanup_scheduler(
    max_age_days: int = CLEANUP_MAX_AGE_DAYS,
    interval_hours: int = CLEANUP_INTERVAL_HOURS,
) -> threading.Thread:
    """启动后台守护清理线程。"""

    def _worker() -> None:
        _stop_event.wait(10)
        while not _stop_event.is_set():
            try:
                run_cleanup_once(max_age_days=max_age_days)
            except Exception as exc:
                logger.error("定时清理执行异常: %s", exc)
            _stop_event.wait(interval_hours * 3600)

    thread = threading.Thread(target=_worker, name="safe-cleanup-scheduler", daemon=True)
    thread.start()
    logger.info("安全白名单清理线程已启动（仅限 uploads/ 与 review_skills/R*，保留 %d 天）", max_age_days)
    return thread
