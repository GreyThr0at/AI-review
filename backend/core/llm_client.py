#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
多配置档 LLM 调用客户端：
1. 根据 ModelProfile 自动适配 API、思考开关、JSON 强约束模式与超时配置；
2. 彻底修复旧版思考文本中出现 ["Signal_A"] 类方括号片段误吞末尾真实指摘 JSON 的缺陷；
3. 实时采集单流吐字速率 (tokens/sec) 上报 RateController，错误耗尽时严格抛出 LLMRetryExhaustedError。
"""

import base64
import json
import logging
import os
import re
import sys
import threading
import time
from typing import Any, Dict, List, Optional, Tuple

from openai import OpenAI

from backend import config as app_config
from backend.config import ModelProfile, get_active_model_profile, now_cst
from backend.contracts import LLMCallResult
from backend.core.rate_controller import RateController
from backend.exceptions import LLMRetryExhaustedError

logger = logging.getLogger(__name__)

RETRY_BACKOFF_SECONDS = [5, 15, 30]

DEFAULT_LIST_JSON_SCHEMA: Dict[str, Any] = {
    "name": "review_items_array",
    "strict": False,
    "schema": {
        "type": "array",
        "items": {"type": "object"},
    },
}

DEFAULT_OBJECT_JSON_SCHEMA: Dict[str, Any] = {
    "name": "review_json_object",
    "strict": False,
    "schema": {
        "type": "object",
    },
}


def strip_think_blocks(raw_text: str) -> str:
    """移除模型输出中可能包含的 <think>...</think> 思考段。"""
    if not raw_text:
        return ""
    cleaned = re.sub(r"<think>.*?</think>", "", raw_text, flags=re.DOTALL)
    # 若存在未闭合的 </think> 尾标签，仅保留其后的正式回答
    if "</think>" in cleaned:
        cleaned = cleaned.rsplit("</think>", 1)[-1]
    return cleaned.strip()


def _try_fix_truncated_json(json_str: str) -> str:
    s = json_str.strip()
    if s.startswith("["):
        last_brace = s.rfind("}")
        if last_brace > 0:
            return s[: last_brace + 1] + "]"
    if s.startswith("{"):
        last_brace = s.rfind("}")
        if last_brace > 0:
            return s[: last_brace + 1]
    return s


def _iter_balanced_json_candidates(text: str) -> List[str]:
    """扫描文本中所有括号平衡的 JSON 数组或对象候选段（不因首个匹配失败或为字符串数组而提前终止）。"""
    candidates: List[str] = []
    n = len(text)
    i = 0
    while i < n:
        ch = text[i]
        if ch in ("[", "{"):
            end_ch = "]" if ch == "[" else "}"
            depth = 0
            in_str = False
            esc = False
            matched_end = -1
            for j in range(i, n):
                c = text[j]
                if esc:
                    esc = False
                    continue
                if c == "\\" and in_str:
                    esc = True
                    continue
                if c == '"':
                    in_str = not in_str
                    continue
                if in_str:
                    continue
                if c == ch:
                    depth += 1
                elif c == end_ch:
                    depth -= 1
                    if depth == 0:
                        matched_end = j
                        break
            if matched_end > i:
                candidates.append(text[i : matched_end + 1])
                i = matched_end + 1
                continue
        i += 1
    return candidates


def _score_json_candidate(parsed: Any, expect_list: bool = True) -> int:
    """为解析成功的 JSON 候选打分：优先选择末尾由字典构成的指摘数组或空数组 []，排斥思考中的 ['Signal_A']。"""
    if isinstance(parsed, list):
        if len(parsed) == 0:
            return 30 if expect_list else 10
        if all(isinstance(x, dict) for x in parsed):
            return 100
        if any(isinstance(x, dict) for x in parsed):
            return 70
        # 纯字符串/数字数组（例如思考中的 ["Signal_A"]）极大概率不是指摘输出
        return 5
    if isinstance(parsed, dict):
        return 60 if not expect_list else 40
    return 0


def extract_json_payload(raw_text: str, expect_list: bool = True) -> Optional[Any]:
    """
    从可能混有思考过程的 LLM 文本中安全提取最终结构化 JSON 对象/数组。
    彻底避免旧版从前往后匹配第一个 `[...]` 吞掉末尾真实 JSON 的缺陷。
    """
    if not raw_text:
        return None
    cleaned = strip_think_blocks(raw_text)
    if not cleaned:
        return None

    # 快速通道：整段就是合法 JSON
    try:
        direct = json.loads(cleaned)
        if isinstance(direct, (list, dict)):
            return direct
    except json.JSONDecodeError:
        pass

    # 第一优先：从后往前解析 ```json ... ``` 代码块
    code_blocks = re.findall(r"```(?:json)?\s*\n?(.*?)\n?\s*```", cleaned, flags=re.DOTALL)
    for block in reversed(code_blocks):
        b = block.strip()
        for attempt_text in (b, re.sub(r"[\x00-\x1f\x7f-\x9f]", " ", b), _try_fix_truncated_json(b)):
            try:
                parsed = json.loads(attempt_text)
                if isinstance(parsed, (list, dict)):
                    return parsed
            except json.JSONDecodeError:
                continue

    # 第二优先：遍历全部平衡括号块，按结构语义打分，分数相同时取最靠后的块
    best_parsed: Any = None
    best_score = -1
    for cand in _iter_balanced_json_candidates(cleaned):
        for attempt_text in (cand, re.sub(r"[\x00-\x1f\x7f-\x9f]", " ", cand)):
            try:
                parsed = json.loads(attempt_text)
            except json.JSONDecodeError:
                continue
            score = _score_json_candidate(parsed, expect_list=expect_list)
            # 思考过程中的 ["Signal_A"] 仅得 5 分，除非毫无其他合法 JSON，否则不作为指摘数组采信
            if expect_list and score < 20:
                continue
            if score >= best_score:
                best_score = score
                best_parsed = parsed
            break

    if best_parsed is not None:
        return best_parsed

    # 第三兜底：尝试修复末尾被截断的 JSON 数组
    last_arr_start = cleaned.rfind("[")
    if last_arr_start >= 0:
        repaired = _try_fix_truncated_json(cleaned[last_arr_start:])
        try:
            parsed = json.loads(repaired)
            if isinstance(parsed, list):
                return parsed
        except json.JSONDecodeError:
            pass

    return None


class LLMClient:
    """统一 OpenAI 兼容 LLM 客户端（集成配置档切换、动态限流上报与安全 JSON 解析）。"""

    def __init__(
        self,
        profile: Optional[ModelProfile] = None,
        rate_controller: Optional[RateController] = None,
        openai_client: Optional[Any] = None,
    ):
        self.profile = profile or get_active_model_profile()
        self.rate_controller = rate_controller
        self._client = openai_client

    def _get_client(self) -> Any:
        if self._client is None:
            self._client = OpenAI(
                api_key=self.profile.api_key,
                base_url=self.profile.api_base_url,
                timeout=self.profile.request_timeout_seconds,
            )
        return self._client

    @staticmethod
    def _guess_image_mime(name: str) -> str:
        ext = os.path.splitext(name or "")[1].lower()
        return {
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".bmp": "image/bmp",
            ".gif": "image/gif",
        }.get(ext, "image/png")

    def call_raw(
        self,
        system_prompt: str,
        user_prompt: str,
        label: str = "",
        thinking_enabled: bool = True,
        temperature: Optional[float] = None,
        images: Optional[List[Tuple[str, bytes]]] = None,
        schedule_mode: str = "immediate",
        cancel_event: Optional[threading.Event] = None,
        response_schema: Optional[Dict[str, Any]] = None,
    ) -> LLMCallResult:
        """执行单次 LLM 推理并返回内容与吞吐探针指标。"""
        current_time_text = now_cst().strftime("%Y/%m/%d %H:%M")
        sys_text = (
            system_prompt.rstrip()
            + f"\n\n【現在日時】: {current_time_text}（Asia/Shanghai、東八区）"
            + "\n日付・時刻の妥当性（未来日付かどうか）を判断する場合は、必ずこの現在日時を基準にすること。"
        )

        effective_thinking_mode = (
            "openai_reasoning"
            if app_config.ENABLE_OPENAI_REASONING
            else self.profile.thinking_mode
        )
        effective_json_schema = (
            self.profile.json_mode == "json_schema"
            or app_config.ENABLE_JSON_SCHEMA_OUTPUT
        )

        think_flag = thinking_enabled and effective_thinking_mode != "disabled"
        final_user = user_prompt
        if effective_thinking_mode == "qwen3_dual" and not think_flag:
            if not final_user.rstrip().endswith("/no_think"):
                final_user = final_user.rstrip() + "\n\n/no_think"

        if images:
            user_content: Any = [{"type": "text", "text": final_user}]
            for img_name, img_bytes in images:
                b64 = base64.b64encode(img_bytes).decode("utf-8")
                mime = self._guess_image_mime(img_name)
                user_content.append(
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:{mime};base64,{b64}"},
                    }
                )
            user_message = {"role": "user", "content": user_content}
        else:
            user_message = {"role": "user", "content": final_user}

        kwargs: Dict[str, Any] = {
            "model": self.profile.model_name,
            "messages": [
                {"role": "system", "content": sys_text},
                user_message,
            ],
            "temperature": self.profile.temperature if temperature is None else temperature,
            "max_tokens": self.profile.max_output_tokens,
        }

        if effective_thinking_mode == "qwen3_dual":
            kwargs["extra_body"] = {"chat_template_kwargs": {"enable_thinking": think_flag}}
        elif effective_thinking_mode == "openai_reasoning" and think_flag:
            kwargs["reasoning_effort"] = app_config.OPENAI_REASONING_EFFORT

        if effective_json_schema and response_schema is not None:
            kwargs["response_format"] = {
                "type": "json_schema",
                "json_schema": response_schema,
            }

        def _invoke() -> LLMCallResult:
            t0 = time.monotonic()
            try:
                completion = self._get_client().chat.completions.create(**kwargs)
            except Exception as exc:
                err_str = str(exc)
                has_optional_ext = ("response_format" in kwargs) or ("reasoning_effort" in kwargs)
                is_unsupported_param = has_optional_ext and (
                    isinstance(exc, TypeError)
                    or exc.__class__.__name__ == "BadRequestError"
                    or any(
                        k in err_str
                        for k in ("400", "response_format", "json_schema", "reasoning_effort", "unexpected keyword")
                    )
                )
                if is_unsupported_param:
                    fallback_kwargs = {
                        k: v for k, v in kwargs.items() if k not in ("response_format", "reasoning_effort")
                    }
                    logger.warning(
                        "LLM端点不支持扩展参数 (%s)，自动降级兼容模式重试 [%s]: %s",
                        ",".join(k for k in ("response_format", "reasoning_effort") if k in kwargs),
                        label,
                        err_str[:160],
                    )
                    t0 = time.monotonic()
                    try:
                        completion = self._get_client().chat.completions.create(**fallback_kwargs)
                    except Exception as retry_exc:
                        if self.rate_controller is not None:
                            r_str = str(retry_exc)
                            if any(k in r_str for k in ("429", "503", "timeout", "Timeout", "ReadTimeout")):
                                self.rate_controller.report_metrics(is_error_or_429=True)
                        raise
                else:
                    if self.rate_controller is not None:
                        is_throttle = any(k in err_str for k in ("429", "503", "timeout", "Timeout", "ReadTimeout"))
                        if is_throttle:
                            self.rate_controller.report_metrics(is_error_or_429=True)
                    raise
            elapsed = max(0.001, time.monotonic() - t0)
            usage = getattr(completion, "usage", None)
            prompt_tokens = int(getattr(usage, "prompt_tokens", 0) or 0)
            completion_tokens = int(getattr(usage, "completion_tokens", 0) or 0)
            tps = completion_tokens / elapsed if completion_tokens > 0 else 0.0

            if self.rate_controller is not None:
                self.rate_controller.report_metrics(
                    tokens_per_sec=tps,
                    completion_tokens=completion_tokens,
                    is_error_or_429=False,
                )

            content = None
            if completion and getattr(completion, "choices", None):
                msg = completion.choices[0].message
                if msg is not None:
                    content = msg.content

            logger.info(
                "LLM完成 [%s] elapsed=%.2fs prompt=%d comp=%d tps=%.1f",
                label,
                elapsed,
                prompt_tokens,
                completion_tokens,
                tps,
            )
            return LLMCallResult(
                content=content,
                prompt_tokens=prompt_tokens,
                completion_tokens=completion_tokens,
                elapsed_seconds=elapsed,
                tokens_per_second=tps,
            )

        if self.rate_controller is not None:
            with self.rate_controller.acquire_slot(
                schedule_mode=schedule_mode,
                cancel_event=cancel_event,
            ):
                return _invoke()
        return _invoke()

    def call_json_with_retry(
        self,
        system_prompt: str,
        user_prompt: str,
        label: str = "",
        thinking_enabled: bool = True,
        temperature: Optional[float] = None,
        images: Optional[List[Tuple[str, bytes]]] = None,
        expect_list: bool = True,
        max_retries: int = 3,
        schedule_mode: str = "immediate",
        cancel_event: Optional[threading.Event] = None,
        response_schema: Optional[Dict[str, Any]] = None,
    ) -> Tuple[Any, LLMCallResult]:
        """带可中断退避重试的结构化 JSON 调用；耗尽重试严格抛出 LLMRetryExhaustedError。"""
        effective_schema = response_schema
        if effective_schema is None and (
            self.profile.json_mode == "json_schema" or app_config.ENABLE_JSON_SCHEMA_OUTPUT
        ):
            effective_schema = DEFAULT_LIST_JSON_SCHEMA if expect_list else DEFAULT_OBJECT_JSON_SCHEMA

        last_err = ""
        for attempt in range(max_retries):
            if cancel_event is not None and cancel_event.is_set():
                raise LLMRetryExhaustedError(f"任务已取消: {label}")
            try:
                res = self.call_raw(
                    system_prompt=system_prompt,
                    user_prompt=user_prompt,
                    label=f"{label} (try {attempt + 1}/{max_retries})",
                    thinking_enabled=thinking_enabled,
                    temperature=temperature,
                    images=images,
                    schedule_mode=schedule_mode,
                    cancel_event=cancel_event,
                    response_schema=effective_schema,
                )
                if res.content is None:
                    last_err = "AI响应content为空（思考过程耗尽max_tokens）"
                else:
                    parsed = extract_json_payload(res.content, expect_list=expect_list)
                    if parsed is not None:
                        return parsed, res
                    last_err = f"无法提取合法JSON: {res.content[:160]}"
            except LLMRetryExhaustedError:
                raise
            except Exception as exc:
                # 窗口挂起信号直接上抛，不重试
                if exc.__class__.__name__ == "WindowPausedInterrupt":
                    raise
                last_err = str(exc)
                logger.warning("LLM调用异常 [%s] attempt=%d: %s", label, attempt + 1, last_err)

            if attempt + 1 < max_retries:
                wait_sec = RETRY_BACKOFF_SECONDS[min(attempt, len(RETRY_BACKOFF_SECONDS) - 1)]
                self._interruptible_sleep(wait_sec, cancel_event)

        raise LLMRetryExhaustedError(
            f"分片 [{label}] 重试 {max_retries} 次后仍失败: {last_err}"
        )

    @staticmethod
    def _interruptible_sleep(seconds: float, cancel_event: Optional[threading.Event]) -> None:
        if cancel_event is None:
            time.sleep(seconds)
            return
        waited = 0.0
        while waited < seconds:
            if cancel_event.is_set():
                return
            step = min(0.5, seconds - waited)
            time.sleep(step)
            waited += step


def _run_self_test() -> None:
    sample = (
        'Wait, checking ["Signal_A"] in row 5... Here is output:\n'
        '[{"category":"記述ミス・Miswriting","severity":"低","location":"A1",'
        '"description":"誤字","suggestion":"修正"}]'
    )
    parsed = extract_json_payload(sample, expect_list=True)
    assert isinstance(parsed, list) and len(parsed) == 1
    assert isinstance(parsed[0], dict)
    assert parsed[0]["location"] == "A1"

    empty_sample = "<think>Looking at [\"X\"] and [1, 2], no issues found.</think>\n```json\n[]\n```"
    assert extract_json_payload(empty_sample, expect_list=True) == []
    print("T06_OK")


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        _run_self_test()
