# Pydantic 数据模型：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据模型定义
"""

from pydantic import BaseModel, Field
from typing import List, Optional
from enum import Enum

from config import now_cst


class ReviewStatus(str, Enum):
    """指摘対応状態"""
    pending = "未対応"
    completed = "対応完了"
    unnecessary = "修正不要"
    incorrect = "誤指摘"


class PointOutItem(BaseModel):
    """单个指摘项"""
    id: str = Field(..., description="指摘ID")
    category: str = Field(..., description="カテゴリ")
    severity: str = Field(..., description="重要度")
    location: str = Field(..., description="指摘箇所")
    description: str = Field(..., description="指摘内容の詳細説明")
    suggestion: str = Field(..., description="修正提案")
    status: ReviewStatus = Field(default=ReviewStatus.pending, description="対応状態")


class ReviewSession(BaseModel):
    """レビューセッション（一次完整的代码审查）"""
    id: str = Field(..., description="セッションID")
    created_at: str = Field(default_factory=lambda: now_cst().isoformat(), description="作成日時")
    files: List[str] = Field(..., description="レビュー対象ファイル名リスト")
    points: List[PointOutItem] = Field(..., description="指摘リスト")
    record_excel_filename: Optional[str] = Field(None, description="AIReviewRecord Excel文件名（履歴からダウンロード可能にするため）")
    record_excel_filename_cn: Optional[str] = Field(None, description="AIReviewRecord 中国語版Excel文件名（指摘本文のみ中国語）")
    skill_review_number: Optional[str] = Field(None, description="レビューに使用したスキルセットのレビュー番号")
    review_number: Optional[str] = Field(None, description="このレビュー固有のレビュー番号（履歴識別用・重複しない）")


class UpdateStatusRequest(BaseModel):
    """指摘状態更新请求"""
    point_id: str = Field(..., description="指摘ID")
    status: ReviewStatus = Field(..., description="新しい対応状態")


class ReviewResponse(BaseModel):
    """レビュー結果响应"""
    session_id: str = Field(..., description="セッションID")
    points: List[PointOutItem] = Field(..., description="指摘リスト")
    total_count: int = Field(..., description="指摘総数")
    message: str = Field(default="レビューが完了しました", description="メッセージ")
    record_excel_path: Optional[str] = Field(None, description="AIReviewRecord Excel文件路径")
    record_excel_filename: Optional[str] = Field(None, description="AIReviewRecord Excel文件名")


class PromptUpdateRequest(BaseModel):
    """提示词更新请求"""
    system_prompt: Optional[str] = Field(None, description="システム提示词")
    user_prompt_template: Optional[str] = Field(None, description="ユーザー提示词テンプレート")