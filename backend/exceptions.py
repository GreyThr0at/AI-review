#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
统一错误码与自定义异常体系。
严格遵循 docs/DESIGN.md 第 2.3 节契约定义。
"""


class AIReviewBaseError(Exception):
    """系统所有可预期业务/基础设施异常的基类。"""

    code: str = "ERR_INTERNAL"
    http_status: int = 500

    def __init__(self, message: str, code: str | None = None, http_status: int | None = None):
        if code is not None:
            self.code = code
        if http_status is not None:
            self.http_status = http_status
        self.message = message
        super().__init__(f"[{self.code}] {message}")


class UnsupportedFileFormatError(AIReviewBaseError):
    """上传非支持扩展名的账票或日志压缩包。"""

    code = "ERR_UNSUPPORTED_EXT"
    http_status = 400


class DocumentParseError(AIReviewBaseError):
    """Excel 文件损坏、加密或无任何可见非空 Sheet。"""

    code = "ERR_DOC_PARSE_FAILED"
    http_status = 422


class SkillPackNotFoundError(AIReviewBaseError):
    """指定的 domain_id 或 skill_review_number 目录不存在或无有效规则。"""

    code = "ERR_SKILL_NOT_FOUND"
    http_status = 404


class LLMRetryExhaustedError(AIReviewBaseError):
    """单分片重试耗尽后仍超时或无法解析合法 JSON。"""

    code = "ERR_LLM_EXHAUSTED"
    http_status = 502


class CleanupForbiddenPathError(AIReviewBaseError):
    """清理目标路径不在 uploads/ 或 review_skills/R* 物理白名单内。"""

    code = "ERR_CLEANUP_FORBIDDEN"
    http_status = 500


class WindowPausedInterrupt(AIReviewBaseError):
    """内部控制信号：night_window 模式下到达早间暂停时刻，保存断点并挂起。"""

    code = "INT_WINDOW_PAUSED"
    http_status = 202
