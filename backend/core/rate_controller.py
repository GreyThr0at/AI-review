#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
夜间时间窗门控器（22:00~08:00）与单流吐字速率感知的自适应并发控制器（16 ↔ 4，冷却 600 秒恢复）。
"""

import logging
import threading
import time
from contextlib import contextmanager
from datetime import datetime
from typing import Callable, Iterator, Optional

from backend.config import (
    NIGHT_WINDOW_END_HHMM,
    NIGHT_WINDOW_START_HHMM,
    ModelProfile,
    get_active_model_profile,
    now_cst,
)
from backend.exceptions import WindowPausedInterrupt

logger = logging.getLogger(__name__)


def _parse_hhmm_to_minutes(hhmm: str) -> int:
    parts = hhmm.strip().split(":")
    if len(parts) != 2:
        raise ValueError(f"无效的 HH:MM 时间格式: {hhmm}")
    hour = int(parts[0])
    minute = int(parts[1])
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        raise ValueError(f"超出范围的 HH:MM 时间: {hhmm}")
    return hour * 60 + minute


class RateController:
    """
    结合东八区夜间时间窗与单流生成速率 (tokens/s) 的动态并发控制器。
    - 夜间窗口内默认并发上限 = profile.night_max_concurrency (16)；
    - 响应异常 (429/503/超时) 或单流 TPS < baseline * degrade_tps_ratio 时，立即降级至 degraded_concurrency (4)，
      锁定冷却 cooldown_seconds (600s) 后自动恢复至夜间并发上限；
    - 处于 night_window 调度模式且离开夜间窗口（如到达 08:00）时，触发 WindowPausedInterrupt 挂起保存断点。
    """

    def __init__(
        self,
        profile: Optional[ModelProfile] = None,
        night_start_hhmm: str = NIGHT_WINDOW_START_HHMM,
        night_end_hhmm: str = NIGHT_WINDOW_END_HHMM,
        clock_fn: Callable[[], datetime] = now_cst,
        monotonic_fn: Callable[[], float] = time.monotonic,
    ):
        self.profile = profile or get_active_model_profile()
        self.night_start_min = _parse_hhmm_to_minutes(night_start_hhmm)
        self.night_end_min = _parse_hhmm_to_minutes(night_end_hhmm)
        self._clock_fn = clock_fn
        self._monotonic_fn = monotonic_fn

        self._cond = threading.Condition()
        self._in_flight = 0
        self._degraded_until: float = 0.0

    def is_within_night_window(self) -> bool:
        """判断当前东八区时间是否处于夜间批处理时间窗内（支持跨午夜如 22:00~08:00）。"""
        now = self._clock_fn()
        cur_min = now.hour * 60 + now.minute
        if self.night_start_min > self.night_end_min:
            return cur_min >= self.night_start_min or cur_min < self.night_end_min
        if self.night_start_min < self.night_end_min:
            return self.night_start_min <= cur_min < self.night_end_min
        return True

    def should_pause(self, schedule_mode: str) -> bool:
        """当任务处于 night_window 模式且不在夜间窗口内时返回 True。"""
        return schedule_mode == "night_window" and not self.is_within_night_window()

    def check_or_pause(self, schedule_mode: str) -> None:
        """检查是否应当早八点挂起；若应挂起则抛出 WindowPausedInterrupt。"""
        if self.should_pause(schedule_mode):
            raise WindowPausedInterrupt("当前不在夜间批处理时间窗内，已保存断点并优雅挂起")

    def is_degraded(self) -> bool:
        return self._monotonic_fn() < self._degraded_until

    def current_concurrency_limit(self) -> int:
        """返回当前实时生效的并发上限（自动感知白昼/夜间及 600 秒降级冷却期）。"""
        if not self.is_within_night_window():
            return max(1, self.profile.day_concurrency)
        if self.is_degraded():
            return max(1, self.profile.degraded_concurrency)
        return max(1, self.profile.night_max_concurrency)

    def report_metrics(
        self,
        tokens_per_sec: float = 0.0,
        completion_tokens: int = 0,
        is_error_or_429: bool = False,
    ) -> bool:
        """
        上报单次 LLM 调用性能探针数据；触发拥塞退避返回 True。
        仅在产出 token 数足够（>=16）或出现 429/超时错误时判定降级，避免空 JSON `[]` 短回复误判。
        """
        threshold = self.profile.baseline_tokens_per_sec * self.profile.degrade_tps_ratio
        should_degrade = is_error_or_429 or (
            completion_tokens >= 16 and tokens_per_sec > 0 and tokens_per_sec < threshold
        )
        if should_degrade:
            with self._cond:
                self._degraded_until = self._monotonic_fn() + self.profile.cooldown_seconds
                logger.warning(
                    "检测到远端 LLM 拥塞 (tps=%.2f, threshold=%.2f, err=%s)，并发上限降级至 %d，冷却 %d 秒",
                    tokens_per_sec,
                    threshold,
                    is_error_or_429,
                    self.profile.degraded_concurrency,
                    self.profile.cooldown_seconds,
                )
            return True
        return False

    @contextmanager
    def acquire_slot(
        self,
        schedule_mode: str = "immediate",
        cancel_event: Optional[threading.Event] = None,
    ) -> Iterator[None]:
        """动态并发槽位上下文管理器（支持降级收窄与冷却恢复后自动放宽）。"""
        with self._cond:
            while True:
                if cancel_event is not None and cancel_event.is_set():
                    break
                self.check_or_pause(schedule_mode)
                limit = self.current_concurrency_limit()
                if self._in_flight < limit:
                    self._in_flight += 1
                    break
                self._cond.wait(timeout=0.5)
        try:
            yield
        finally:
            with self._cond:
                if self._in_flight > 0:
                    self._in_flight -= 1
                self._cond.notify_all()
