# 存储服务：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
存储服务：保存和加载指摘数据到JSON文件
"""

import json
import os
import logging
import threading
from typing import Dict, Optional

from config import DATA_DIR, REVIEWS_FILE
from models import ReviewSession, PointOutItem, ReviewStatus

logger = logging.getLogger(__name__)


class StorageService:
    """指摘数据存储服务"""

    def __init__(self):
        self.data_dir = DATA_DIR
        self.reviews_file = REVIEWS_FILE
        self._lock = threading.RLock()  # reviews.json並行書き込み防止（クリーンアップスレッドとAPI）
        self._ensure_dirs()
        self.sessions: Dict[str, ReviewSession] = {}
        self._load_data()

    def _ensure_dirs(self):
        """确保数据目录存在"""
        os.makedirs(self.data_dir, exist_ok=True)
        if not os.path.exists(self.reviews_file):
            with open(self.reviews_file, 'w', encoding='utf-8') as f:
                json.dump({}, f, ensure_ascii=False)

    def _load_data(self):
        """从文件加载已有数据"""
        try:
            with open(self.reviews_file, 'r', encoding='utf-8') as f:
                data = json.load(f)
            for session_id, session_data in data.items():
                self.sessions[session_id] = ReviewSession(**session_data)
            logger.info(f"加载了 {len(self.sessions)} 个レビューセッション")
        except Exception as e:
            logger.warning(f"加载数据失败: {str(e)}，将使用空数据")
            self.sessions = {}

    def _save_data(self):
        """保存数据到文件（スレッド間の並行書き込みをロックで保護）"""
        try:
            with self._lock:
                data = {}
                for session_id, session in self.sessions.items():
                    data[session_id] = session.model_dump()
                with open(self.reviews_file, 'w', encoding='utf-8') as f:
                    json.dump(data, f, ensure_ascii=False, indent=2)
            logger.info(f"数据已保存到 {self.reviews_file}")
        except Exception as e:
            logger.error(f"保存数据失败: {str(e)}")

    def save_session(self, session: ReviewSession):
        """保存レビューセッション"""
        with self._lock:
            self.sessions[session.id] = session
            self._save_data()

    def get_session(self, session_id: str) -> Optional[ReviewSession]:
        """获取レビューセッション"""
        return self.sessions.get(session_id)

    def get_all_sessions(self) -> Dict[str, ReviewSession]:
        """获取所有レビューセッション"""
        return self.sessions

    def update_point_status(self, session_id: str, point_id: str, new_status: ReviewStatus) -> Optional[PointOutItem]:
        """更新指摘の対応状態"""
        session = self.sessions.get(session_id)
        if not session:
            logger.warning(f"セッション {session_id} が見つかりません")
            return None

        for point in session.points:
            if point.id == point_id:
                point.status = new_status
                self._save_data()
                logger.info(f"指摘 {point_id} の状態を {new_status} に更新しました")
                return point

        logger.warning(f"指摘 {point_id} がセッション {session_id} に見つかりません")
        return None

    def delete_session(self, session_id: str) -> bool:
        """删除レビューセッション"""
        with self._lock:
            if session_id in self.sessions:
                del self.sessions[session_id]
                self._save_data()
                return True
            return False