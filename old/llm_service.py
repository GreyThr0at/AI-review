# LLM 调用服务（约1688行，核心模块）：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
LLM服务：调用大模型生成指摘
使用OpenAI SDK直接调用（兼容私有部署）
逻辑：すべての(skill × chunk)タスクをスレッドプールで並列にLLM呼び出し（並列レビュー）、
category使用skill的cause_category
"""

import os
import json
import re
import uuid
import time
import base64
import logging
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Dict, Callable, Optional, Tuple

from openai import OpenAI

from config import (
    API_BASE_URL, API_KEY, MODEL_NAME, THINKING_ENABLED,
    MAX_PARALLEL_LLM_CALLS, now_cst,
)
from models import PointOutItem, ReviewStatus
from skill_loader_service import ReviewSkill
from excel_reader_service import ExcelChunk

logger = logging.getLogger(__name__)


# ================= 重试间隔配置 =================
# 重试之间的递增等待秒数（指数退避策略，避免短时间内连续触发429限流）
RETRY_BACKOFF_SECONDS = [5, 15, 30]  # 第1次重试等5秒, 第2次等15秒, 第3次等30秒


class LLMService:
    """LLM指摘生成服务"""

    def __init__(self):
        self.client = OpenAI(
            api_key=API_KEY,
            base_url=API_BASE_URL
        )
        self.model_name = MODEL_NAME
        self.thinking_enabled = THINKING_ENABLED  # 默认thinking开关，可被外部覆盖

    def _call_llm(self, system_prompt: str, user_prompt: str, label: str = "", thinking_enabled: bool = None, images: Optional[List[Tuple[str, bytes]]] = None) -> object:
        """
        統一的LLM调用方法，根据thinking_enabled开关决定是否启用thinking模式

        采用双保险策略关闭thinking（解决extra_body参数在某些vLLM版本不生效的问题）：
        1. Prompt标记 /no_think：Qwen3模型层硬开关，在user prompt末尾追加
           /no_think 指令，模型会直接跳过thinking过程（最可靠）
        2. extra_body.chat_template_kwargs.enable_thinking：API层参数（辅助）

        Args:
            system_prompt: 系统提示词
            user_prompt: 用户提示词
            label: 日志标识（文件名/chunk标识）
            thinking_enabled: thinking开关（None=使用self.thinking_enabled，
                              並列実行時はワーカースレッドごとに値を固定するため明示的に渡す）
            images: 添付画像のリスト [(表示名, 画像bytes), ...]
                    指定時はマルチモーダルcontent（text+image_url）で送信する

        Returns:
            LLM completion对象
        """
        # 並列実行時にグローバル状態の書き換え競合を避けるため、値を確定させる
        think_flag = self.thinking_enabled if thinking_enabled is None else thinking_enabled

        # 大模型は学習時点より後の日付を知らないため、現在日時を必ずsystem promptに添付する
        # （未来日付の誤指摘防止。日付妥当性の判断はこの日時を基準にさせる）
        current_time_text = now_cst().strftime('%Y/%m/%d %H:%M')
        system_prompt = (
            system_prompt.rstrip()
            + f"\n\n【現在日時】: {current_time_text}（Asia/Shanghai、東八区）"
            + "\n日付・時刻の妥当性（未来日付かどうか等）を判断する場合は、必ずこの現在日時を基準にすること。"
              "この日時より後の日付のみを未来日付として扱う。"
        )

        logger.info(f"调用LLM (thinking={'ON' if think_flag else 'OFF'}, images={len(images) if images else 0}): {label}")

        # ===== 双保险1：Prompt标记（模型层硬开关，最可靠） =====
        # Qwen3支持 /think 和 /no_think 标记控制是否进行思考
        # /no_think 会让模型直接输出答案，不生成thinking内容
        final_user_prompt = user_prompt
        if not think_flag:
            # 在user prompt末尾追加 /no_think 指令
            # 确保标记在最后，且与正文用换行分隔
            if not user_prompt.rstrip().endswith('/no_think'):
                final_user_prompt = user_prompt.rstrip() + "\n\n/no_think"
            logger.info(f"已追加 /no_think 标记到user prompt（模型层硬关闭thinking）")

        # ===== userメッセージのcontent構築 =====
        # 画像がある場合はマルチモーダル形式（text + image_urlの配列）、
        # ない場合は従来どおりテキストのみ
        if images:
            user_content: list = [{"type": "text", "text": final_user_prompt}]
            for img_name, img_bytes in images:
                b64 = base64.b64encode(img_bytes).decode('utf-8')
                mime = self._guess_image_mime(img_name)
                user_content.append({
                    "type": "image_url",
                    "image_url": {"url": f"data:{mime};base64,{b64}"}
                })
            user_message = {"role": "user", "content": user_content}
        else:
            user_message = {"role": "user", "content": final_user_prompt}

        # 构建调用参数
        kwargs = {
            "model": self.model_name,
            "messages": [
                {"role": "system", "content": system_prompt},
                user_message
            ],
            "temperature": 0.3,
            "max_tokens": 16384,
        }

        # ===== 双保险2：API层参数（辅助，部分vLLM版本支持） =====
        kwargs["extra_body"] = {
            "chat_template_kwargs": {
                "enable_thinking": think_flag
            }
        }

        logger.info(f"LLM调用参数: thinking_enabled={think_flag}, "
                    f"prompt标记={'/no_think' if not think_flag else '无'}, "
                    f"extra_body.enable_thinking={think_flag}")

        return self.client.chat.completions.create(**kwargs)

    @staticmethod
    def _guess_image_mime(name: str) -> str:
        """ファイル名から画像のMIMEタイプを推定する"""
        ext = os.path.splitext(name)[1].lower() if name else ""
        return {
            '.png': 'image/png',
            '.jpg': 'image/jpeg',
            '.jpeg': 'image/jpeg',
            '.bmp': 'image/bmp',
            '.gif': 'image/gif',
        }.get(ext, 'image/png')

    def generate_review_by_skills(self, excel_contents: Dict[str, str], skills: List[ReviewSkill]) -> List[PointOutItem]:
        """
        按每个skill逐个调用LLM生成指摘
        
        Args:
            excel_contents: Excel文件内容字典 {filename: text_content}
            skills: ReviewSkill列表
            
        Returns:
            指摘列表（每个指摘的category是skill的cause_category）
        """
        all_points: List[PointOutItem] = []

        if not excel_contents:
            return [
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category="エラー",
                    severity="高",
                    location="なし",
                    description="Excel/CSVファイルが提供されていません。",
                    suggestion="ファイルをアップロードしてください",
                    status=ReviewStatus.pending
                )
            ]

        if not skills:
            logger.warning("没有加载到任何skill，使用通用review")
            return self.generate_review_generic(excel_contents)

        # 对每个skill进行审查
        for skill in skills:
            logger.info(f"使用skill '{skill.name}' (cause_category='{skill.cause_category}') 进行review...")
            
            try:
                points = self._review_with_skill(excel_contents, skill)
                all_points.extend(points)
                logger.info(f"skill '{skill.name}' 生成 {len(points)} 条指摘")
            except Exception as e:
                logger.error(f"skill '{skill.name}' review失败: {str(e)}")
                all_points.append(
                    PointOutItem(
                        id=str(uuid.uuid4()),
                        category=skill.cause_category,
                        severity="高",
                        location="全体",
                        description=f"スキル「{skill.cause_category}」のレビュー中にエラーが発生しました: {str(e)}",
                        suggestion="システム管理者に連絡してください",
                        status=ReviewStatus.pending
                    )
                )

        return all_points

    def generate_review_by_chunks(self, chunks: List[ExcelChunk], skills: List[ReviewSkill], progress_callback: Callable = None, thinking_enabled: bool = None, points_callback: Callable = None, error_callback: Callable = None, cancel_event: threading.Event = None) -> List[PointOutItem]:
        """
        並列レビュー：すべての(skill × chunk)タスクをスレッドプールで並列にLLM呼び出し

        旧来の「skillを1つずつ、chunkを1つずつ」逐次実行ではなく、
        全タスクを並列ディスパッチすることでレビュー速度を大幅に向上させる。

        Args:
            chunks: ExcelChunk列表（按sheet分片的内容）
            skills: ReviewSkill列表
            progress_callback: 进度回调函数，参数为(step, total, skill_name, chunk_label, points_count, skills_progress)
                               skills_progressは各skillの{completed, errors, total}スナップショット（並列表示用）
            thinking_enabled: thinking模式开关（None=使用默认配置）
            points_callback: 指摘流式回调函数，参数为(points_list, skill_name, chunk_label)，
                             各タスク完了時に呼ばれ、前端可实时显示
            error_callback: 错误回调函数，参数为(skill_name, chunk_label, error_message, retry_exhausted)，
                            用于向前端通知某个chunk review失败（不会作为PointOutItem返回）
            cancel_event: 取消事件（threading.Event）。set()されると新規LLM呼び出しを中断し、
                          未実行タスクをキャンセルして部分結果を返す（レビューのキャンセル機能用）

        Returns:
            指摘列表（每个指摘的category是skill的cause_category）
        """
        # 应用thinking开关（如果指定了则覆盖默认值）
        if thinking_enabled is not None:
            self.thinking_enabled = thinking_enabled
            logger.info(f"thinking模式已设置为: {'ON' if thinking_enabled else 'OFF'}")

        def _is_cancelled() -> bool:
            """レビューがキャンセルされたかどうか"""
            return cancel_event is not None and cancel_event.is_set()

        # 並列ワーカー用にthinkingの値を固定（実行中のグローバル書き換え競合を避ける）
        think_flag = self.thinking_enabled
        all_points: List[PointOutItem] = []

        if not chunks:
            return [
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category="エラー",
                    severity="高",
                    location="なし",
                    description="Excel/CSVファイルが提供されていません。",
                    suggestion="ファイルをアップロードしてください",
                    status=ReviewStatus.pending
                )
            ]

        if not skills:
            logger.warning("没有加载到任何skill，使用通用review")
            return self.generate_review_generic_chunks(chunks)

        # 全(skill × chunk)タスクを構築
        # ※ chunk優先（round-robin）で並べる：タスクキューの先頭に異なるスキルの
        #   タスクが並ぶため、ワーカーが最初から複数スキルを同時に処理できる。
        #   skill優先で並べると最初のスキルがキューを占有し、並列に見えなくなる。
        tasks = []
        for c_idx, chunk in enumerate(chunks):
            for s_idx, skill in enumerate(skills):
                tasks.append({"s_idx": s_idx, "c_idx": c_idx, "skill": skill, "chunk": chunk})

        total_steps = len(tasks)
        max_workers = max(1, min(MAX_PARALLEL_LLM_CALLS, total_steps))
        logger.info(f"並列レビュー開始: {len(skills)} skills × {len(chunks)} chunks = {total_steps} tasks, "
                    f"並列数={max_workers}")

        # スレッドセーフな進捗管理
        state_lock = threading.Lock()
        completed_steps = 0
        per_skill_completed = [0] * len(skills)
        per_skill_errors = [0] * len(skills)

        def _skills_snapshot() -> List[Dict]:
            """各skillの進捗スナップショット（フロントの並列表示用）"""
            return [
                {
                    "skill": skills[i].cause_category,
                    "completed": per_skill_completed[i],
                    "errors": per_skill_errors[i],
                    "total": len(chunks),
                }
                for i in range(len(skills))
            ]

        def _worker(task: Dict):
            """ワーカースレッド：1つの(skill, chunk)タスクをレビューする"""
            # キャンセル済みの場合は新規LLM呼び出しをスキップ
            if _is_cancelled():
                return task, [], False, "", True
            skill = task["skill"]
            chunk = task["chunk"]
            try:
                points, failed, error_msg = self._review_chunk_with_retry(skill, chunk, think_flag, cancel_event=cancel_event)
            except Exception as e:
                # _review_chunk_with_retry内で捕捉されなかった予期しないエラー
                logger.error(f"ワーカーで予期しないエラー: skill={skill.cause_category}, chunk={chunk.chunk_id}: {e}")
                points, failed, error_msg = [], True, str(e)
            # LLM呼び出し中にキャンセルされた場合、結果を破棄してキャンセル扱いにする
            if _is_cancelled():
                return task, [], False, "", True
            return task, points, failed, error_msg, False

        # キャンセル時は実行中タスクの完了を待たずに抜けるため、with構文ではなく明示的にshutdownする
        executor = ThreadPoolExecutor(max_workers=max_workers)
        future_to_task = {executor.submit(_worker, t): t for t in tasks}
        was_cancelled = False
        try:
            for future in as_completed(future_to_task):
                # キャンセルされたら以降の結果処理を打ち切り
                if _is_cancelled():
                    was_cancelled = True
                    break

                task = future_to_task[future]
                skill = task["skill"]
                chunk = task["chunk"]

                try:
                    task, points, failed, error_msg, task_cancelled = future.result()
                except Exception as e:
                    logger.error(f"並列タスク結果取得エラー: {str(e)}")
                    points, failed, error_msg, task_cancelled = [], True, str(e), False

                if task_cancelled:
                    # キャンセルされたタスクの結果は集計しない
                    continue

                # 進捗カウンタを更新（スレッドセーフ）
                with state_lock:
                    completed_steps += 1
                    per_skill_completed[task["s_idx"]] += 1
                    if failed:
                        per_skill_errors[task["s_idx"]] += 1
                    step = completed_steps
                    snapshot = _skills_snapshot()

                # 失敗時はエラーイベントを通知（全体reviewは継続）
                if failed and error_callback:
                    error_callback(skill.cause_category, chunk.label, error_msg, True)

                # 指摘をストリーム通知（完了順。複数skillの指摘が混在して届く）
                if points_callback and points:
                    points_callback(points, skill.cause_category, chunk.label)

                # 進捗通知（skills_progressスナップショット付き）
                if progress_callback:
                    progress_callback(step, total_steps, skill.cause_category, chunk.label,
                                      len(points), snapshot)

                all_points.extend(points)
        finally:
            if was_cancelled:
                # 未実行のタスクをキャンセルし、実行中タスクの完了を待たない
                # （実行中のLLM呼び出しは完了するが、結果は破棄される）
                for f in future_to_task:
                    f.cancel()
                executor.shutdown(wait=False)
                logger.info("並列レビューがキャンセルされました: 未実行タスクを中断しました")
            else:
                executor.shutdown(wait=True)

        if was_cancelled:
            logger.info(f"並列レビューはキャンセルされました（部分結果 {len(all_points)} 件）")
            return all_points

        logger.info(f"並列レビュー完了: {total_steps} tasks, 指摘 {len(all_points)} 件, "
                    f"エラー {sum(per_skill_errors)} 件")
        return all_points

    def generate_review_by_cases(self, chunks: List[ExcelChunk], skills: List[ReviewSkill], progress_callback: Callable = None, thinking_enabled: bool = None, points_callback: Callable = None, error_callback: Callable = None, cancel_event: threading.Event = None) -> List[PointOutItem]:
        """
        SWIケース並列レビュー：1ケース=1LLM呼び出し（全スキルを1回の呼び出しに統合）

        従来の(skill × chunk)タスク矩阵ではなく、1テストケースにつき
        1回のLLM呼び出しで全スキルの観点をまとめてレビューする。
        並列化は「複数ケースの同時レビュー」で行う（スキル並列ではなくケース並列）。

        Args:
            chunks: ExcelChunkリスト（SWIモードでは1ケース=1チャンク）
            skills: ReviewSkillリスト（全スキルを1呼び出しに統合）
            progress_callback: 進捗コールバック (step, total, skill_name, chunk_label, points_count, skills_progress)
                               ※ SWI統合モードでは step/total=ケース進捗、
                                 skills_progressは各スキルの{completed, errors, total}=
                                 (完了ケース数, エラーケース数, 総ケース数)のロックステップ snapshots
            thinking_enabled: thinkingモードスイッチ（None=デフォルト使用）
            points_callback: 指摘ストリーミングコールバック (points_list, skill_name, chunk_label)
            error_callback: エラーコールバック (skill_name, chunk_label, error_message, retry_exhausted)
            cancel_event: キャンセルイベント

        Returns:
            指摘リスト（各指摘のcategoryはLLMが選択したスキルのcause_category）
        """
        # thinkingスイッチの適用（指定された場合デフォルトを上書き）
        if thinking_enabled is not None:
            self.thinking_enabled = thinking_enabled
            logger.info(f"thinkingモード設定: {'ON' if thinking_enabled else 'OFF'}")

        def _is_cancelled() -> bool:
            return cancel_event is not None and cancel_event.is_set()

        # 並列ワーカー用にthinkingの値を固定
        think_flag = self.thinking_enabled
        all_points: List[PointOutItem] = []

        if not chunks:
            return []

        if not skills:
            logger.warning("スキルが読み込まれていません。SWI統合レビューは実行できません")
            return self.generate_review_generic_chunks(chunks)

        # 全スキルを統合したシステムプロンプト（1回構築して全ケースで共有）
        combined_system_prompt = self._build_swi_combined_system_prompt(skills)

        # タスク=1ケース（全スキル統合）
        tasks = [{"c_idx": i, "chunk": c} for i, c in enumerate(chunks)]
        total_steps = len(tasks)
        max_workers = max(1, min(MAX_PARALLEL_LLM_CALLS, total_steps))
        logger.info(f"SWIケース並列レビュー開始: {len(skills)} スキル統合 × {len(chunks)} ケース = {total_steps} タスク, "
                    f"並列数={max_workers}（1ケース=1LLM呼び出し）")

        # スレッドセーフな進捗管理（全スキルが各ケースに適用されるためロックステップ）
        state_lock = threading.Lock()
        completed_cases = 0
        error_cases = 0
        num_skills = len(skills)

        def _skills_snapshot() -> List[Dict]:
            """各スキルの進捗snapshot（ケース進捗と同期。全スキル同じ値になる）"""
            return [
                {
                    "skill": skills[i].cause_category,
                    "completed": completed_cases,
                    "errors": error_cases,
                    "total": total_steps,
                }
                for i in range(num_skills)
            ]

        def _worker(task: Dict):
            """ワーカースレッド：1ケースを全スキル統合でレビューする"""
            if _is_cancelled():
                return task, [], False, "", True
            chunk = task["chunk"]
            try:
                points, failed, error_msg = self._review_case_with_retry(
                    combined_system_prompt, skills, chunk, think_flag, cancel_event=cancel_event)
            except Exception as e:
                logger.error(f"ワーカーで予期しないエラー: ケース={chunk.chunk_id}: {e}")
                points, failed, error_msg = [], True, str(e)
            if _is_cancelled():
                return task, [], False, "", True
            return task, points, failed, error_msg, False

        executor = ThreadPoolExecutor(max_workers=max_workers)
        future_to_task = {executor.submit(_worker, t): t for t in tasks}
        was_cancelled = False
        try:
            for future in as_completed(future_to_task):
                if _is_cancelled():
                    was_cancelled = True
                    break

                task = future_to_task[future]
                chunk = task["chunk"]

                try:
                    task, points, failed, error_msg, task_cancelled = future.result()
                except Exception as e:
                    logger.error(f"並列タスク結果取得エラー: {str(e)}")
                    points, failed, error_msg, task_cancelled = [], True, str(e), False

                if task_cancelled:
                    continue

                with state_lock:
                    completed_cases += 1
                    if failed:
                        error_cases += 1
                    step = completed_cases
                    snapshot = _skills_snapshot()

                # 失敗時はエラーイベント通知（全体reviewは継続）
                if failed and error_callback:
                    error_callback("全スキル統合", chunk.label, error_msg, True)

                # 指摘をストリーミング通知（1ケース完了ごと、複数カテゴリ混在）
                if points_callback and points:
                    points_callback(points, "全スキル統合", chunk.label)

                # 進捗通知（step/total=ケース進捗）
                if progress_callback:
                    progress_callback(step, total_steps, "全スキル統合", chunk.label,
                                      len(points), snapshot)

                all_points.extend(points)
        finally:
            if was_cancelled:
                for f in future_to_task:
                    f.cancel()
                executor.shutdown(wait=False)
                logger.info("SWIケース並列レビューがキャンセルされました: 未実行タスクを中断しました")
            else:
                executor.shutdown(wait=True)

        if was_cancelled:
            logger.info(f"SWIケース並列レビューはキャンセルされました（部分結果 {len(all_points)} 件）")
            return all_points

        logger.info(f"SWIケース並列レビュー完了: {total_steps} ケース, 指摘 {len(all_points)} 件, "
                    f"エラー {error_cases} ケース")
        return all_points

    def _review_case_with_retry(self, combined_system_prompt: str, skills: List[ReviewSkill], chunk: ExcelChunk, thinking_flag: bool = None, cancel_event: threading.Event = None):
        """
        1ケースの全スキル統合LLMレビュー（リトライ付き）
        並列ワーカースレッドから呼ばれるためスレッドセーフな実装

        Returns:
            (points_list, failed, error_message) のタプル
        """
        max_retries = 3
        retry_count = 0
        last_error_msg = ""

        user_prompt = self._build_swi_case_user_prompt_combined(chunk)
        chunk_images = getattr(chunk, 'images', None) or None

        while retry_count < max_retries:
            if cancel_event is not None and cancel_event.is_set():
                logger.info(f"レビューがキャンセルされました: ケース={chunk.chunk_id}")
                return [], True, "キャンセルされました"

            try:
                logger.info(f"LLM呼び出し（全スキル統合）: ケース={chunk.chunk_id}, retry={retry_count}, "
                            f"images={len(chunk_images) if chunk_images else 0}")
                completion = self._call_llm(
                    combined_system_prompt, user_prompt,
                    label=f"全スキル統合, ケース={chunk.chunk_id}",
                    thinking_enabled=thinking_flag,
                    images=chunk_images
                )

                raw_content = self._get_response_content(completion, chunk.chunk_id)
                if raw_content is None:
                    retry_count += 1
                    last_error_msg = "AIの応答が空でした（thinkingプロセスが長すぎた可能性があります）"
                    logger.warning(f"LLM応答がNone, 再試行 {retry_count}/{max_retries}")
                    self._wait_before_retry(retry_count, chunk.chunk_id, cancel_event=cancel_event)
                    continue

                logger.info(f"LLM応答 for ケース={chunk.chunk_id}: {raw_content[:300]}...")

                # 複数カテゴリ許容の解析（categoryはスキル一覧から検証）
                points = self._parse_response_multi_category(raw_content, skills)

                # thinkingエラー指摘の検出（単一スキル版と同じキーワード）
                is_thinking_error = False
                if len(points) == 1:
                    error_desc = points[0].description
                    error_suggestion = points[0].suggestion
                    thinking_error_keywords = [
                        "思考プロセスが長すぎてJSON出力が生成されませんでした",
                        "思考プロセスが出力に混入",
                        "出力形式が不正",
                        "AIからの応答内容が空",
                        "AIの出力形式が不正",
                        "手動で確認",
                    ]
                    for kw in thinking_error_keywords:
                        if kw in error_desc or kw in error_suggestion:
                            is_thinking_error = True
                            last_error_msg = error_desc if error_desc else error_suggestion
                            break

                if is_thinking_error:
                    retry_count += 1
                    logger.warning(f"thinkingエラー指摘を検出, 再試行 {retry_count}/{max_retries}")
                    self._wait_before_retry(retry_count, chunk.chunk_id, cancel_event=cancel_event)
                    continue

                # locationにシート名・テスト項目No・行番号が含まれるよう正規化（保証）
                points = self._normalize_swi_point_locations(points, chunk)
                logger.info(f"解析 {len(points)} 件の指摘 for ケース={chunk.chunk_id}")
                return points, False, ""

            except Exception as e:
                retry_count += 1
                last_error_msg = str(e)
                logger.error(f"LLM呼び出し失敗: ケース={chunk.chunk_id}: {str(e)}, 再試行={retry_count}")
                if retry_count >= max_retries:
                    return [], True, f"AI指摘生成中にエラーが発生しました（ケース: {chunk.label}）: {str(e)}"
                self._wait_before_retry(retry_count, chunk.chunk_id, cancel_event=cancel_event)

        if not last_error_msg:
            last_error_msg = "AIの応答が空でした"
        error_message = (f"AIの応答が生成されませんでした（ケース: {chunk.label}）。"
                         f"{max_retries}回再試行しましたが成功しませんでした。最後のエラー: {last_error_msg}")
        logger.error(f"LLM応答が継続的にNone（thinkingプロセスが全tokenを消費）: ケース={chunk.chunk_id}")
        return [], True, error_message

    def _normalize_swi_point_locations(self, points: List[PointOutItem], chunk: ExcelChunk) -> List[PointOutItem]:
        """
        SWI指摘のlocationを正規化する（レビュアーがテストケースを特定できることを保証）

        LLMがlocationにシート名・テスト項目No・行番号を含めなかった場合
        （例:「検査結果1/2 備考Remarks」のような列名だけの出力）、
        chunk.swi_location（例:「5.テスト項目(停止機能付き) 1（行15）」）で補完する：
        - locationが空/不明 → swi_location をそのまま設定
        - シート名を含むが行番号がない → 行番号のみ追記
        - どちらもない → swi_location を先頭に付与
        行番号（「行170」等）が既に含まれる場合はLLMの出力を尊重してそのまま返す。
        """
        prefix = getattr(chunk, 'swi_location', '')
        if not prefix:
            return points
        # prefix = "{シート名} {テスト項目No}（行{行番号}）" から行番号を抽出
        m = re.search(r'（行(\d+)）\s*$', prefix)
        row_str = m.group(1) if m else None
        for p in points:
            loc = (p.location or '').strip()
            if not loc or loc == '不明':
                p.location = prefix
                continue
            # 行番号が既に含まれる場合は位置特定可能と判断し、LLM出力を尊重
            if row_str and re.search(rf'行\s*{row_str}(?!\d)|(?<!\d){row_str}\s*行', loc):
                continue
            if chunk.sheet_name and chunk.sheet_name in loc:
                # シート名は含むが行番号がない → 行番号だけ補う
                p.location = f"{loc}（行{row_str}）" if row_str else loc
            else:
                # シート名・テスト項目Noともない → prefixを先頭に付与
                p.location = f"{prefix} {loc}"
        return points

    def _review_chunk_with_retry(self, skill: ReviewSkill, chunk: ExcelChunk, thinking_flag: bool = None, cancel_event: threading.Event = None):
        """
        単一の(skill × chunk)タスクのLLMレビュー（リトライ付き）
        並列ワーカースレッドから呼び出されるためスレッドセーフな実装
        （OpenAIクライアントはスレッドセーフ、実行中にインスタンス状態を書き換えない）

        Args:
            skill: ReviewSkill
            chunk: ExcelChunk
            thinking_flag: thinking开关（None=self.thinking_enabledを使用）
            cancel_event: 取消事件。set()されている場合は即座に中断する

        Returns:
            (points_list, failed, error_message) のタプル
            - points_list: 解析された指摘リスト（失敗時は空リスト）
            - failed: リトライ上限に達して失敗したかどうか
            - error_message: 失敗時のエラーメッセージ
        """
        max_retries = 3  # 最大重试次数
        retry_count = 0
        last_error_msg = ""

        system_prompt = self._build_skill_system_prompt(skill, prompt_kind=getattr(chunk, 'prompt_kind', 'swra'))
        user_prompt = self._build_chunk_user_prompt(skill, chunk)
        # SWIチャンクに添付されたログ画像（無い場合はNone＝従来のテキストのみ送信）
        chunk_images = getattr(chunk, 'images', None) or None

        while retry_count < max_retries:
            # キャンセルされた場合は即座に中断
            if cancel_event is not None and cancel_event.is_set():
                logger.info(f"レビューがキャンセルされました: skill={skill.cause_category}, chunk={chunk.chunk_id}")
                return [], True, "キャンセルされました"

            try:
                logger.info(f"调用LLM: skill={skill.cause_category}, chunk={chunk.chunk_id}, retry={retry_count}, images={len(chunk_images) if chunk_images else 0}")
                completion = self._call_llm(
                    system_prompt, user_prompt,
                    label=f"skill={skill.cause_category}, chunk={chunk.chunk_id}",
                    thinking_enabled=thinking_flag,
                    images=chunk_images
                )

                # 安全地获取响应内容
                raw_content = self._get_response_content(completion, chunk.chunk_id)

                if raw_content is None:
                    retry_count += 1
                    last_error_msg = "AIの応答が空でした（thinkingプロセスが長すぎた可能性があります）"
                    logger.warning(f"LLM响应为None, 重试 {retry_count}/{max_retries}")
                    self._wait_before_retry(retry_count, chunk.chunk_id, cancel_event=cancel_event)
                    continue

                logger.info(f"LLM响应 for skill={skill.cause_category}, chunk={chunk.chunk_id}: {raw_content[:300]}...")

                # 解析LLM返回的JSON
                points = self._parse_response(raw_content, skill.cause_category)

                # 检查是否是"thinking过程太长"或解析失败的错误指摘，需要重试
                is_thinking_error = False
                if len(points) == 1:
                    error_desc = points[0].description
                    error_suggestion = points[0].suggestion
                    # 检查description和suggestion中的错误关键词
                    thinking_error_keywords = [
                        "思考プロセスが長すぎてJSON出力が生成されませんでした",
                        "思考プロセスが出力に混入",
                        "出力形式が不正",
                        "AIからの応答内容が空",
                        "AIの出力形式が不正",
                        "手動で確認",
                    ]
                    for kw in thinking_error_keywords:
                        if kw in error_desc or kw in error_suggestion:
                            is_thinking_error = True
                            last_error_msg = error_desc if error_desc else error_suggestion
                            break

                if is_thinking_error:
                    retry_count += 1
                    logger.warning(f"检测到thinking错误指摘, 重试 {retry_count}/{max_retries}")
                    self._wait_before_retry(retry_count, chunk.chunk_id, cancel_event=cancel_event)
                    continue

                logger.info(f"解析 {len(points)} 条指摘 for skill={skill.cause_category}, chunk={chunk.chunk_id}")
                # 成功（ストリーム通知と進捗通知は generate_review_by_chunks 側で行う）
                return points, False, ""

            except Exception as e:
                retry_count += 1
                last_error_msg = str(e)
                logger.error(f"LLM调用失败: skill={skill.cause_category}, chunk={chunk.chunk_id}: {str(e)}, retry={retry_count}")
                if retry_count >= max_retries:
                    logger.error(f"LLM调用达到最大重试次数: skill={skill.cause_category}, chunk={chunk.chunk_id}")
                    return [], True, f"AI指摘生成中にエラーが発生しました（スキル: {skill.cause_category}）: {str(e)}"
                # 继续重试，先等待一段时间（递增间隔）
                self._wait_before_retry(retry_count, chunk.chunk_id, cancel_event=cancel_event)

        # リトライ上限に到達（応答がNone、またはthinkingエラー指摘の繰り返し）
        if not last_error_msg:
            last_error_msg = "AIの応答が空でした"
        error_message = (f"AIの応答が生成されませんでした（スキル: {skill.cause_category}）。"
                         f"{max_retries}回再試行しましたが成功しませんでした。最後のエラー: {last_error_msg}")
        logger.error(f"LLM响应持续为None（thinking过程消耗所有token）: skill={skill.cause_category}, chunk={chunk.chunk_id}")
        return [], True, error_message

    def _wait_before_retry(self, retry_count: int, chunk_id: str = "", cancel_event: threading.Event = None):
        """
        重试前等待一段时间，间隔递增（指数退避策略）
        cancel_eventが指定されている場合は0.5秒単位で中断可能（キャンセル時に即座に戻る）

        Args:
            retry_count: 已重试次数（1=第一次重试前等待, 2=第二次, ...）
            chunk_id: chunk标识，仅用于日志
            cancel_event: 取消事件。set()されると待機を中断して即座に戻る
        """
        if retry_count <= 0:
            return
        # 取第retry_count次重试的等待秒数，超出数组范围则取最后一个
        idx = min(retry_count - 1, len(RETRY_BACKOFF_SECONDS) - 1)
        wait_seconds = RETRY_BACKOFF_SECONDS[idx]
        logger.info(f"等待 {wait_seconds} 秒后重试 (chunk={chunk_id}, retry={retry_count})")

        # キャンセルイベントがない場合は通常のスリープ
        if cancel_event is None:
            time.sleep(wait_seconds)
            return

        # 0.5秒単位でスリープし、キャンセルされたら即座に戻る
        waited = 0.0
        while waited < wait_seconds:
            if cancel_event.is_set():
                logger.info(f"待機中にレビューがキャンセルされたため待機を中断 (chunk={chunk_id})")
                return
            sleep_step = min(0.5, wait_seconds - waited)
            time.sleep(sleep_step)
            waited += sleep_step

    def _build_chunk_user_prompt(self, skill: ReviewSkill, chunk: ExcelChunk) -> str:
        """
        构建chunk专用的user prompt（prompt_kindでSWRA/SWIを切り替える）
        """
        # SWIテストケースチャンクは専用プロンプトを使用
        if getattr(chunk, 'prompt_kind', 'swra') == 'swi':
            return self._build_swi_case_user_prompt(skill, chunk)

        # 如果是分片的一部分，添加分片信息提示
        chunk_info = ""
        if chunk.total_parts > 1:
            chunk_info = f"\n【分片情報】: このシートは内容が長いため{chunk.total_parts}分割されています。これは第{chunk.part_index}/{chunk.total_parts}部分です。他の部分も別途レビューされます。"

        return f"""以下のSWRA帳票を、スキル「{skill.cause_category}」の観点でレビューし、問題をJSON配列で出力してください。

【ファイル名】: {chunk.source_file}
【シート名】: {chunk.sheet_name}{chunk_info}
【ファイル内容】:
{chunk.text_content}

JSON配列を出力してください："""

    def _build_swi_case_user_prompt(self, skill: ReviewSkill, chunk: ExcelChunk) -> str:
        """
        SWIテストケース1件専用のuser prompt（chunk.text_contentは
        swi_reader_service._build_case_textで構築済み）
        """
        img_note = ""
        if chunk.images:
            img_names = ", ".join(n for n, _ in chunk.images)
            img_note = f"""

【添付ログ画像】: {len(chunk.images)}枚（{img_names}）
画像はこのテストケースの実際のテスト実施時ログの証跡です。
画像の内容と（期待）出力・許容誤差・備考の記載を照合し、テスト結果の妥当性を確認してください。"""

        return f"""以下のSWIソフトウェア個別試験のテストケース（1件）を、スキル「{skill.cause_category}」の観点でレビューし、問題をJSON配列で出力してください。

{chunk.text_content}{img_note}

【レビュー観点】: スキル「{skill.cause_category}」に記載の問題パターン

JSON配列を出力してください："""

    def generate_review_generic_chunks(self, chunks: List[ExcelChunk]) -> List[PointOutItem]:
        """
        通用review（没有skill时的回退方案），基于chunks
        """
        all_points = []
        for chunk in chunks:
            all_points.append(
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category="その他",
                    severity="中",
                    location=chunk.label,
                    description="レビュースキルが読み込まれていません。スキルファイルをreview_skillsディレクトリに配置してください。",
                    suggestion="review_skillsディレクトリにskillファイル(.md)を追加してください",
                    status=ReviewStatus.pending
                )
            )
        return all_points

    def _review_with_skill(self, excel_contents: Dict[str, str], skill: ReviewSkill) -> List[PointOutItem]:
        """
        使用单个skill对Excel内容进行review
        
        Args:
            excel_contents: Excel文件内容字典
            skill: 单个ReviewSkill
            
        Returns:
            该skill产生的指摘列表
        """
        all_points: List[PointOutItem] = []
        max_retries = 3  # 最大重试次数

        for file_name, file_content in excel_contents.items():
            # 构建skill专用的prompt
            system_prompt = self._build_skill_system_prompt(skill)
            user_prompt = self._build_skill_user_prompt(skill, file_name, file_content)

            retry_count = 0
            success = False  # 标记是否成功获取到有效指摘
            while retry_count < max_retries:
                try:
                    logger.info(f"调用LLM: skill={skill.cause_category}, file={file_name}, retry={retry_count}")
                    completion = self._call_llm(
                        system_prompt, user_prompt,
                        label=f"skill={skill.cause_category}, file={file_name}"
                    )

                    # 安全地获取响应内容
                    raw_content = self._get_response_content(completion, file_name)
                    
                    if raw_content is None:
                        retry_count += 1
                        logger.warning(f"LLM响应为None, 重试 {retry_count}/{max_retries}")
                        continue

                    logger.info(f"LLM响应 for skill={skill.cause_category}, file={file_name}: {raw_content[:300]}...")

                    # 解析LLM返回的JSON
                    points = self._parse_response(raw_content, skill.cause_category)
                    
                    # 检查是否是"thinking过程太长"的错误指摘，需要重试
                    is_thinking_error = False
                    if len(points) == 1:
                        error_desc = points[0].description
                        thinking_error_keywords = [
                            "思考プロセスが長すぎてJSON出力が生成されませんでした",
                            "思考プロセスが出力に混入",
                            "出力形式が不正",
                            "AIからの応答内容が空",
                        ]
                        for kw in thinking_error_keywords:
                            if kw in error_desc:
                                is_thinking_error = True
                                break
                    
                    if is_thinking_error:
                        retry_count += 1
                        logger.warning(f"检测到thinking错误指摘, 重试 {retry_count}/{max_retries}")
                        continue
                    
                    logger.info(f"解析 {len(points)} 条指摘 for skill={skill.cause_category}, file={file_name}")
                    all_points.extend(points)
                    success = True
                    break  # 成功解析，跳出重试循环

                except Exception as e:
                    retry_count += 1
                    logger.error(f"LLM调用失败: skill={skill.cause_category}, file={file_name}: {str(e)}, retry={retry_count}")
                    if retry_count >= max_retries:
                        logger.error(f"LLM调用达到最大重试次数: skill={skill.cause_category}, file={file_name}")
                        all_points.append(
                            PointOutItem(
                                id=str(uuid.uuid4()),
                                category=skill.cause_category,
                                severity="高",
                                location=file_name,
                                description=f"AI指摘生成中にエラーが発生しました（スキル: {skill.cause_category}): {str(e)}",
                                suggestion="システム管理者に連絡してください",
                                status=ReviewStatus.pending
                            )
                        )
                        break  # 达到最大重试次数，跳出重试循环
                    # 继续重试
            
            # 重试耗尽但不是因为异常退出（_get_response_content一直返回None）
            if not success and retry_count >= max_retries:
                logger.error(f"LLM响应持续为None（thinking过程消耗所有token）: skill={skill.cause_category}, file={file_name}")
                all_points.append(
                    PointOutItem(
                        id=str(uuid.uuid4()),
                        category=skill.cause_category,
                        severity="中",
                        location=file_name,
                        description=f"AIの思考プロセスが長すぎて指摘出力が生成されませんでした（スキル: {skill.cause_category}）。3回再試行しましたが成功しませんでした。",
                        suggestion="ファイル内容を減らすか、より小さいファイルで再試行してください",
                        status=ReviewStatus.pending
                    )
                )

        return all_points

    def _build_skill_system_prompt(self, skill: ReviewSkill, prompt_kind: str = "swra") -> str:
        """
        构建skill专用的system prompt（prompt_kindでSWRA/SWIを切り替える）
        """
        if prompt_kind == 'swi':
            return self._build_swi_system_prompt(skill)
        return f"""あなたは経験豊富なソフトウェア品質保証エンジニアです。
以下のレビュースキルに従って、SWRA帳票をレビューしてください。

【レビュースキル】: {skill.cause_category}
【スキル説明】: {skill.description}

【スキル内容】:
{skill.content}

【出力形式】
必ずJSON配列形式で出力してください。思考プロセスは簡潔にしてください。
各指摘のcategoryフィールドには「{skill.cause_category}」を設定してください。
```json
[
  {{
    "category": "{skill.cause_category}",
    "severity": "重要度（高/中/低）",
    "location": "指摘箇所（シート名、要件ID、セル位置など）",
    "description": "指摘内容の詳細説明",
    "suggestion": "修正提案"
  }}
]
```

【重要】
- 指摘がない場合は [] を出力
- 日本語で記述
- categoryは必ず「{skill.cause_category}」にする
- JSONのみを出力、説明文や思考プロセスは一切不要
- 思考プロセス（「The user wants」「I need to」「Let me」等）は出力に含めない
- 出力は```json```コードブロックまたはJSON配列のみ"""

    def _build_swi_system_prompt(self, skill: ReviewSkill) -> str:
        """
        SWIテストケースレビュー専用のsystem prompt
        """
        return f"""あなたは経験豊富なソフトウェア品質保証エンジニアです。
以下のレビュースキルに従って、SWIソフトウェア個別試験のテスト結果（成績書のテストケース1件）をレビューしてください。

【レビュースキル】: {skill.cause_category}
【スキル説明】: {skill.description}

【スキル内容】:
{skill.content}

【レビュー対象】
SWI成績書の1テストケース（テスト目的・テスト要件・テスト手順・（期待）出力、許容誤差・対象モデル・検査結果Check・備考Remarks）。
備考にログの記載（「ログ」「Log」「log」を含む）があるテストケースには、実際のテスト実施時のログ画像が添付されています。

【判定方針】
- テスト結果が正しく妥当な場合は指摘しない（[] を出力）。正しいケースを指摘しないことが最優先
- 備考の内容が（期待）出力・許容誤差の単純なコピー・引用であるケースは、テストが単純な場合は問題ではない
- ログ画像が添付されている場合は、画像の内容と（期待）出力・許容誤差・備考の記載を照合し、
  実測値と期待値の不一致、確認すべき項目の未確認、ログの取得範囲不足等を確認する
- B/Nの2機種があるケースでは、Checkや備考の機種表記と対象モデルの整合性を確認する
- テスト結果として不備があると判断した場合のみ、具体的にどこが問題かを指摘する

【出力形式】
必ずJSON配列形式で出力してください。思考プロセスは簡潔にしてください。
各指摘のcategoryフィールドには「{skill.cause_category}」を設定してください。
```json
[
  {{
    "category": "{skill.cause_category}",
    "severity": "重要度（高/中/低）",
    "location": "指摘箇所（シート名、テスト項目IDなど）",
    "description": "指摘内容の詳細説明（テストのどこに問題があるか具体的に）",
    "suggestion": "修正提案"
  }}
]
```

【重要】
- 指摘がない（テストが正しく実施されている）場合は [] を出力
- 日本語で記述
- categoryは必ず「{skill.cause_category}」にする
- JSONのみを出力、説明文や思考プロセスは一切不要
- 思考プロセス（「The user wants」「I need to」「Let me」等）は出力に含めない
- 出力は```json```コードブロックまたはJSON配列のみ"""

    def _build_swi_combined_system_prompt(self, skills: List[ReviewSkill]) -> str:
        """
        SWI用：全スキルを1つに統合したsystem prompt（1ケース=1LLM呼び出しモデル）

        各スキルの内容を列挙し、AIは1ケースを全スキルの観点で総合レビューし、
        指摘ごとに最も適切なスキルのcause_categoryをcategoryに設定する。
        """
        categories_list = "\n".join(f"- {s.cause_category}" for s in skills)
        skill_sections = []
        for i, s in enumerate(skills, start=1):
            skill_sections.append(f"""### スキル{i}: {s.cause_category}
【説明】: {s.description}
【内容】:
{s.content}""")
        skills_text = "\n\n".join(skill_sections)

        return f"""あなたは経験豊富なソフトウェア品質保証エンジニアです。
以下の{len(skills)}種類のレビュースキルすべての観点から、SWIソフトウェア個別試験の
テスト結果（成績書のテストケース1件）を総合的にレビューしてください。

【適用するスキルのカテゴリ一覧】（指摘のcategoryにはこの中から最も適切なものを1つ選ぶ）
{categories_list}

{skills_text}

【レビュー対象】
SWI成績書の1テストケース（テスト目的・テスト要件・テスト手順・（期待）出力、許容誤差・対象モデル・検査結果Check・備考Remarks）。
備考にログの記載（「ログ」「Log」「log」を含む、または.zip等のファイル名言及）がある
テストケースには、実際のテスト実施時のログ画像が添付されています。

【判定方針】
- テスト結果が正しく妥当な場合は指摘しない（[] を出力）。正しいケースを指摘しないことが最優先
- 備考の内容が（期待）出力・許容誤差の単純なコピー・引用であるケースは、テストが単純な場合は問題ではない
- ログ画像が添付されている場合は、画像の内容と（期待）出力・許容誤差・備考の記載を照合し、
  実測値と期待値の不一致、確認すべき項目の未確認、ログの取得範囲不足等を確認する
- B/Nの2機種があるケースでは、Checkや備考の機種表記と対象モデルの整合性を確認する
- どのスキルの観点にも該当しない軽微な表現揺れ等は指摘しない
- テスト結果として不備があると判断した場合のみ、具体的にどこが問題かを指摘する

【出力形式】
必ずJSON配列形式で出力してください。思考プロセスは簡潔にしてください。
各指摘のcategoryフィールドには、上記カテゴリ一覧の中から最も適切なものを設定してください。
```json
[
  {{
    "category": "カテゴリ一覧から選択（例: テスト結果報告の不備・Inadequate Test Result Report）",
    "severity": "重要度（高/中/低）",
    "location": "指摘箇所。形式「シート名 テスト項目No（Excel行番号） 対象項目」（例: 5.テスト項目(タッチプローブ機能動作確認) 156（行170） 検査結果1/2 備考Remarks）",
    "description": "指摘内容の詳細説明（テストのどこに問題があるか具体的に）",
    "suggestion": "修正提案"
  }}
]
```

【重要】
- 指摘がない（テストが正しく実施されている）場合は [] を出力
- 日本語で記述
- categoryは必ずカテゴリ一覧の文字列（コード・英文名を含む形）と完全に一致させる
- locationには必ず入力の【シート名】と【テストケース】記載のテスト項目No＋（Excel行番号）を含めること。
  列名や画像名だけ（例:「検査結果1/2 備考Remarks」）では、レビュアーがどのテストケースか特定できないため不十分。
  対象箇所（列名等）はテスト項目No・行番号の後に追記する
- 1ケースについて複数スキルにまたがる指摘がある場合は、それぞれ別の指摘として出力してよい
- JSONのみを出力、説明文や思考プロセスは一切不要
- 思考プロセス（「The user wants」「I need to」「Let me」等）は出力に含めない
- 出力は```json```コードブロックまたはJSON配列のみ"""

    def _build_swi_case_user_prompt_combined(self, chunk: ExcelChunk) -> str:
        """
        SWI用：全スキル統合レビューのuser prompt（1ケース）
        chunk.text_contentはswi_reader_service._build_case_textで構築済み
        """
        img_note = ""
        if chunk.images:
            img_names = ", ".join(n for n, _ in chunk.images)
            img_note = f"""

【添付ログ画像】: {len(chunk.images)}枚（{img_names}）
画像はこのテストケースの実際のテスト実施時ログの証跡です。
画像の内容と（期待）出力・許容誤差・備考の記載を照合し、テスト結果の妥当性を確認してください。
複数機種（B/N）の画像がある場合は各機種の証跡を分けて確認してください。"""

        return f"""以下のSWIソフトウェア個別試験のテストケース（1件）を、上記の全スキルの観点から総合的にレビューし、問題をJSON配列で出力してください。

{chunk.text_content}{img_note}

JSON配列を出力してください："""

    def _parse_response_multi_category(self, raw_content: str, skills: List[ReviewSkill]) -> List[PointOutItem]:
        """
        複数カテゴリ許容の応答解析（SWI全スキル統合レビュー用）

        categoryはLLMが出力した値を検証して使用する：
        1. スキルのcause_categoryと完全一致 → そのまま使用
        2. 部分一致（日本語部分/英語部分の包含関係） → 一致したスキルのcause_categoryに正規化
        3. 一致なし → 最初のスキルのcause_category（フォールバック）
        """
        # JSON抽出は_parse_responseと同じロジックを使うため、ダミーのcause_categoryで解析
        # ただしcategory強制書き換えを避けるため、ここで独自に解析する
        json_str = self._extract_json(raw_content)

        if not json_str:
            # thinking検出のフォールバック（_parse_responseと同様の指摘を生成）
            fallback = self._parse_response(raw_content, skills[0].cause_category)
            return fallback

        data = None
        for attempt in range(3):
            try:
                data = json.loads(json_str)
                break
            except json.JSONDecodeError:
                if attempt == 0:
                    json_str = re.sub(r'[\x00-\x1f\x7f-\x9f]', ' ', json_str)
                elif attempt == 1:
                    json_str = self._try_fix_truncated_json(json_str)
                else:
                    return self._parse_response(raw_content, skills[0].cause_category)

        if data is None:
            return self._parse_response(raw_content, skills[0].cause_category)

        if isinstance(data, dict):
            data = [data]
        elif not isinstance(data, list):
            data = []

        # カテゴリ正規化テーブル（完全一致 + 部分一致用のキー）
        exact_categories = {s.cause_category for s in skills}
        # 日本語部分・英語部分の索引（部分一致用）
        partial_index = []
        for s in skills:
            cat = s.cause_category
            if '・' in cat:
                jp, en = cat.split('・', 1)
                partial_index.append((jp, cat))
                partial_index.append((en, cat))
            else:
                partial_index.append((cat, cat))

        def _normalize_category(value: str) -> str:
            """LLM出力のcategoryをスキルのcause_categoryに正規化する"""
            if not value or not isinstance(value, str):
                return skills[0].cause_category
            v = value.strip()
            # 完全一致
            if v in exact_categories:
                return v
            # 部分一致（カテゴリ名を含む、またはカテゴリ名に含まれる）
            for key, cat in partial_index:
                if key and (key in v or v in key):
                    return cat
            # 「・」区切りを部分的に含む場合（例: 「テスト結果報告の不備」のみ）
            for s in skills:
                if s.cause_category.split('・')[0] in v:
                    return s.cause_category
            return skills[0].cause_category

        points = []
        for item in data:
            if not isinstance(item, dict):
                continue
            try:
                point = PointOutItem(
                    id=str(uuid.uuid4()),
                    category=_normalize_category(item.get("category", "")),
                    severity=item.get("severity", "中"),
                    location=item.get("location", "不明"),
                    description=item.get("description", ""),
                    suggestion=item.get("suggestion", ""),
                    status=ReviewStatus.pending
                )
                points.append(point)
            except Exception as e:
                logger.warning(f"指摘項目の解析に失敗: {str(e)}, item: {item}")

        return points

    def _build_skill_user_prompt(self, skill: ReviewSkill, file_name: str, file_content: str) -> str:
        """
        构建skill专用的user prompt
        """
        return f"""以下のSWRA帳票を、スキル「{skill.cause_category}」の観点でレビューし、問題をJSON配列で出力してください。

【ファイル名】: {file_name}
【ファイル内容】:
{file_content}

JSON配列を出力してください："""

    def _get_response_content(self, completion, file_name: str) -> str:
        """
        安全地获取LLM响应内容，支持Qwen thinking模式
        
        关键逻辑：
        - message.content 是LLM的实际输出（可能包含JSON）
        - message.reasoning / reasoning_content 是thinking过程，永远不作为响应内容
        - 如果content为None或全是thinking过程，返回None触发重试
        """
        if not completion or not completion.choices or len(completion.choices) == 0:
            logger.error(f"LLM返回空响应 for {file_name}")
            return None

        message = completion.choices[0].message
        if message is None:
            logger.error(f"LLM返回None消息 for {file_name}")
            return None

        # 只使用message.content作为响应内容
        # reasoning/reasoning_content是thinking过程，永远不使用
        raw_content = message.content
        
        if raw_content is None:
            # content为None说明LLM没有生成实际输出（thinking消耗了所有token）
            # 不使用reasoning字段，直接返回None触发重试
            logger.warning(f"LLM content为None for {file_name}（thinking消耗了所有token），返回None触发重试")
            return None
        
        # content有值，检查是否包含thinking过程
        filtered = self._filter_thinking_content(raw_content, file_name)
        if filtered is None:
            logger.warning(f"content全是thinking过程 for {file_name}, 返回None触发重试")
            return None
        
        return filtered

    def _filter_thinking_content(self, raw_content: str, file_name: str) -> str:
        """
        主动过滤LLM响应中的thinking过程内容
        策略：先尝试提取JSON，如果成功则只返回JSON部分
        如果无法提取JSON，判断是否是thinking过程，返回None触发重试
        
        重要：空JSON [] 表示"无指摘"，是正常结果，不应触发重试
        """
        # 第零步：快速检查是否是空JSON（无指摘的正常结果）
        stripped = raw_content.strip()
        if stripped == '[]' or stripped == '```json\n[]\n```' or stripped == '{}':
            logger.info(f"LLM返回空JSON（无指摘）for {file_name}, 这是正常结果")
            return raw_content
        
        # 第一步：尝试提取JSON代码块
        code_block_pattern = r'```(?:json)?\s*\n?(.*?)\n?\s*```'
        code_matches = re.findall(code_block_pattern, raw_content, re.DOTALL)
        if code_matches:
            # 找到了JSON代码块，只返回代码块内容
            json_content = code_matches[-1].strip()
            logger.info(f"从thinking内容中提取到JSON代码块 for {file_name}")
            return f"```json\n{json_content}\n```"
        
        # 第二步：尝试找到裸JSON数组/对象（不在代码块中）
        # 需要区分真正的JSON和thinking中的单元格引用如[A] xxx
        for i, ch in enumerate(raw_content):
            if ch in ('[', '{'):
                # 检查后面是否看起来像JSON
                remaining = raw_content[i:]
                # JSON数组应该以["或[{开头，JSON对象应该以{"开头
                if len(remaining) > 2 and remaining[1] in ('"', '{', '[', '\n', ' '):
                    # 尝试匹配到结束括号
                    end_char = ']' if ch == '[' else '}'
                    depth = 0
                    in_string = False
                    escape_next = False
                    for j in range(len(remaining)):
                        c = remaining[j]
                        if escape_next:
                            escape_next = False
                            continue
                        if c == '\\' and in_string:
                            escape_next = True
                            continue
                        if c == '"' and not escape_next:
                            in_string = not in_string
                            continue
                        if in_string:
                            continue
                        if c == ch:
                            depth += 1
                        elif c == end_char:
                            depth -= 1
                            if depth == 0:
                                json_candidate = remaining[:j+1]
                                # 验证是否是有效JSON
                                try:
                                    import json as json_mod
                                    data = json_mod.loads(json_candidate)
                                    logger.info(f"从thinking内容中提取到裸JSON for {file_name}")
                                    return json_candidate
                                except:
                                    break  # 不是有效JSON，继续搜索
                    break  # 只尝试第一个看起来像JSON的起始
        
        # 第三步：无法提取JSON，判断是否是thinking过程
        # thinking过程的特征：包含自我对话、分析、计划等
        
        # 3a: 如果内容中完全没有JSON结构（无[或{），且包含第一人称/自我对话 → 纯thinking
        has_json_structure = ('[' in raw_content or '{' in raw_content)
        if not has_json_structure:
            # 没有JSON结构，检查是否是thinking过程
            thinking_patterns_no_json = [
                # 第一人称代词（最可靠的thinking指标）
                r'\bI\b',
                r'\bme\b',
                r'\bmy\b',
                # 自我对话/分析
                r'Wait',
                r'Okay',
                r'Hmm',
                r'Actually',
                r'Looking at',
                r'Now',
                r'So',
                r'First',
                r'Let\'s see',
                r'I see',
                r'On second thought',
                r'Going through',
                r'Reviewing',
                r'Checking',
                r'I notice',
                r'It seems',
                r'I observe',
                r'After reviewing',
                r'Upon examining',
                r'The document',
                r'This appears',
                r'However',
                r'The user wants',
                r'I need to',
                r'I must',
                r'Let me',
                r'I should',
                r'I will',
                r'Based on',
                r'According to',
                r'Let\'s',
                r'I need to identify',
                r'I will analyze',
                r'I must analyze',
                r'One more',
                r'Re-reading',
                # Markdown斜体thinking（Qwen常见）
                r'\*[^*]+\*',  # *text* 斜体，thinking常用
                # Markdown加粗标题
                r'\*\*Analysis\*\*',
                r'\*\*Scan',
                r'\*\*Finding',
                r'\*\*Review\*\*',
                r'\*\*Observation',
                r'\*\*Thought',
                r'\*\*Note',
                r'\*\*Conclusion',
                # 日文thinking
                r'思考プロセス',
                r'分析',
            ]
            
            thinking_match_count = sum(1 for pat in thinking_patterns_no_json if re.search(pat, raw_content))
            # 如果匹配3个以上thinking模式，判定为纯thinking
            if thinking_match_count >= 3:
                logger.warning(f"无JSON结构且匹配{thinking_match_count}个thinking模式 for {file_name}, 内容长度={len(raw_content)}, 返回None触发重试")
                return None
        
        # 3b: 有JSON结构但前面有大量thinking内容 → 也需要检查
        thinking_patterns = [
            # 英文thinking - 常见模式（含*前缀和无*前缀）
            r'\*\s*Wait[,.]',
            r'\*\s*Okay[,.]',
            r'\*\s*Checking',
            r'\*\s*Re-reading',
            r'\*\s*One more',
            r'\*\s*However',
            r'The user wants',
            r'I need to',
            r'I must',
            r'Let me',
            r'I should',
            r'I will',
            r'Based on',
            r'According to',
            r'Let\'s',
            r'I need to identify',
            r'I will analyze',
            r'I must analyze',
            r'\*\*Analysis\*\*',
            r'\*\*Scan',
            r'\*\*Finding',
            r'\*\*Review\*\*',
            r'\*\*Observation',
            r'\*\*Thought',
            r'\*\*Note',
            r'\*\*Conclusion',
            # 新增常见thinking模式
            r'Wait,',
            r'Okay,',
            r'Hmm,',
            r'Actually,',
            r'Looking at',
            r'Now,',
            r'So,',
            r'First,',
            r'I see',
            r'I notice',
            r'It seems',
            r'I observe',
            r'After reviewing',
            r'Upon examining',
            r'Going through',
            r'Reviewing the',
            r'Checking the',
            r'On second thought',
            # 日文thinking
            r'思考プロセス',
            r'分析.*?\n\n',
        ]
        
        is_thinking = any(re.search(pat, raw_content) for pat in thinking_patterns)
        
        if is_thinking:
            # thinking过程，没有JSON → 返回None触发重试
            logger.warning(f"检测到thinking过程（无法提取JSON）for {file_name}, 内容长度={len(raw_content)}, 返回None触发重试")
            return None
        
        # 既没有JSON也没有thinking模式 → 可能是其他无效输出
        # 检查内容是否太短或看起来不像有效指摘
        # 注意：空JSON [] 已经在第零步处理了，这里只处理其他过短内容
        if len(raw_content) < 20:
            logger.warning(f"LLM输出内容过短 for {file_name}, 长度={len(raw_content)}, 返回None触发重试")
            return None
        
        # 无法判断，返回原始内容让_parse_response处理
        return raw_content

    def generate_review_generic(self, excel_contents: Dict[str, str]) -> List[PointOutItem]:
        """
        通用review（没有skill时的回退方案）
        """
        # 简单的通用review
        all_points = []
        for file_name, file_content in excel_contents.items():
            all_points.append(
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category="その他",
                    severity="中",
                    location=file_name,
                    description="レビュースキルが読み込まれていません。スキルファイルをreview_skillsディレクトリに配置してください。",
                    suggestion="review_skillsディレクトリにskillファイル(.md)を追加してください",
                    status=ReviewStatus.pending
                )
            )
        return all_points

    def _parse_response(self, raw_content: str, cause_category: str) -> List[PointOutItem]:
        """解析LLM返回的JSON内容，确保category使用skill的cause_category"""
        json_str = self._extract_json(raw_content)
        
        # 如果没有找到JSON，尝试从thinking过程后面查找
        if not json_str:
            thinking_end_patterns = [
                r'Thinking Process:.*?\n\n',
                r'\*\*Thinking Process\*\*:.*?\n\n',
                r'思考过程:.*?\n\n',
                r'分析.*?\n\n',
            ]
            for pattern in thinking_end_patterns:
                match = re.search(pattern, raw_content, re.DOTALL)
                if match:
                    remaining = raw_content[match.end():]
                    json_str = self._extract_json(remaining)
                    if json_str:
                        logger.info(f"从thinking过程后提取到JSON")
                        break
        
        if not json_str:
            logger.warning(f"无法从LLM响应中提取JSON，原始内容长度: {len(raw_content)}")
            # 检测thinking过程内容（日文和英文模式）
            thinking_indicators = [
                "Thinking Process", "思考", "分析", "Scan",
                "The user wants", "I need to", "I must", "Let me",
                "I should", "Based on", "According to", "Let's",
                "However, the detailed", "I must analyze"
            ]
            has_thinking = any(ind in raw_content for ind in thinking_indicators)
            if has_thinking:
                logger.warning("检测到thinking过程但无JSON输出，可能是token限制导致截断")
                return [
                    PointOutItem(
                        id=str(uuid.uuid4()),
                        category=cause_category,
                        severity="中",
                        location="不明",
                        description="AIの思考プロセスが長すぎてJSON出力が生成されませんでした。",
                        suggestion="ファイル内容を減らすか、より小さいファイルで再試行してください",
                        status=ReviewStatus.pending
                    )
                ]
            # 非thinking内容但无法提取JSON：截断显示
            # 检查是否是thinking过程内容（英文思考模式）
            desc_text = raw_content[:500] if len(raw_content) > 500 else raw_content
            # 如果内容看起来是thinking过程，给出更明确的提示
            if any(kw in desc_text for kw in ["The user wants", "I need to", "Let me", "I must", "Scan", "However"]):
                desc_text = "AIの思考プロセスが出力に混入しました。JSON形式の指摘が生成されませんでした。"
            return [
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category=cause_category,
                    severity="中",
                    location="不明",
                    description=desc_text,
                    suggestion="AIの出力形式が不正です。再度レビューを実行してください",
                    status=ReviewStatus.pending
                )
            ]

        data = None
        for attempt in range(3):
            try:
                data = json.loads(json_str)
                break
            except json.JSONDecodeError as e:
                logger.warning(f"JSON解析失败 (attempt {attempt+1}): {str(e)}")
                if attempt == 0:
                    json_str = re.sub(r'[\x00-\x1f\x7f-\x9f]', ' ', json_str)
                elif attempt == 1:
                    json_str = self._try_fix_truncated_json(json_str)
                else:
                    logger.error(f"JSON解析彻底失败")
                    return [
                        PointOutItem(
                            id=str(uuid.uuid4()),
                            category=cause_category,
                            severity="中",
                            location="不明",
                            description=raw_content[:2000] if len(raw_content) > 2000 else raw_content,
                            suggestion="AIの出力形式が不正です。手動で確認してください",
                            status=ReviewStatus.pending
                        )
                    ]

        if data is None:
            return [
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category=cause_category,
                    severity="中",
                    location="不明",
                    description=raw_content[:2000] if len(raw_content) > 2000 else raw_content,
                    suggestion="AIの出力形式が不正です。手動で確認してください",
                    status=ReviewStatus.pending
                )
            ]

        if isinstance(data, dict):
            data = [data]
        elif not isinstance(data, list):
            data = []

        points = []
        for item in data:
            if not isinstance(item, dict):
                continue
            try:
                # 强制使用skill的cause_category作为category值
                point = PointOutItem(
                    id=str(uuid.uuid4()),
                    category=cause_category,  # 强制使用skill定义的cause_category
                    severity=item.get("severity", "中"),
                    location=item.get("location", "不明"),
                    description=item.get("description", ""),
                    suggestion=item.get("suggestion", ""),
                    status=ReviewStatus.pending
                )
                points.append(point)
            except Exception as e:
                logger.warning(f"解析指摘项失败: {str(e)}, item: {item}")

        return points

    def _extract_json(self, text: str) -> str:
        """从文本中提取JSON内容，支持Qwen thinking模式的输出"""
        # 先尝试提取代码块中的JSON
        pattern = r'```(?:json)?\s*\n?(.*?)\n?\s*```'
        matches = re.findall(pattern, text, re.DOTALL)
        if matches:
            return matches[-1].strip()

        # Qwen thinking模式：更彻底地移除thinking过程内容
        # 这些模式会匹配thinking过程的开始到结束
        thinking_patterns = [
            # 明确的thinking标记
            r'Thinking Process:.*?\n\n',
            r'\*\*Thinking Process\*\*:.*?\n\n',
            r'思考过程:.*?\n\n',
            r'分析.*?\n\n',
            # Qwen3.5 thinking模式：thinking内容通常以<think>开始
            r'<think>.*?</think>',
            # 英文thinking过程：以"The user wants"等开头的长段描述
            r'(?:The user wants|I need to|Let me|I must|I should|Let\'s|Based on|According to).*?(?=\n\n```|\n\n\[|\n\n\{)',
        ]
        for tp in thinking_patterns:
            text = re.sub(tp, '', text, flags=re.DOTALL)
        
        # 移除thinking结束标记
        text = re.sub(r'</think>', '', text)

        # 查找第一个JSON数组或对象的起始位置
        bracket_start = -1
        for i, ch in enumerate(text):
            if ch in ('[', '{'):
                bracket_start = i
                break
        
        if bracket_start == -1:
            return ""

        start_char = text[bracket_start]
        end_char = ']' if start_char == '[' else '}'
        
        depth = 0
        in_string = False
        escape_next = False
        
        for i in range(bracket_start, len(text)):
            ch = text[i]
            
            if escape_next:
                escape_next = False
                continue
            
            if ch == '\\' and in_string:
                escape_next = True
                continue
            
            if ch == '"' and not escape_next:
                in_string = not in_string
                continue
            
            if in_string:
                continue
            
            if ch == start_char:
                depth += 1
            elif ch == end_char:
                depth -= 1
                if depth == 0:
                    return text[bracket_start:i+1].strip()

        return text[bracket_start:].strip()

    def _try_fix_truncated_json(self, json_str: str) -> str:
        """尝试修复截断的JSON"""
        if json_str.strip().startswith('['):
            last_brace = json_str.rfind('}')
            if last_brace > 0:
                return json_str[:last_brace+1] + ']'
        
        if json_str.strip().startswith('{'):
            last_brace = json_str.rfind('}')
            if last_brace > 0:
                return json_str[:last_brace+1]
        
        return json_str