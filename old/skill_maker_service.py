# Skill 自动生成服务：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Skill作成サービス：
ReviewRecord Excel（指摘・原因区分・対策の3列を持つレビュー記録）をアップロードし、
原因区分ごとにLLMで検出パターンを归纳して review skill markdown を自動生成する。

「skill制作手順.txt」の工程1〜5をシステム化したもの:
  工程1-3: ReviewRecord Excel → 原因区分ごとのレコード分组（generate_csv_by_cause.py 相当）
  工程4-5: LLMでパターン归纳 → skill markdown 生成（8部構成テンプレート準拠）

スキルセットはレビュー番号（例: R20260928_153012_ab12）ごとのバッチディレクトリに保存される:
  SKILL_DIR/<レビュー番号>/skill_generated_<原因区分>.md
これにより複数ユーザーが同時にスキル作成しても相互に上書きされない。
レビュー実行時は「作成時に指定したレビュー番号」または「最新バッチ」のスキルが使われる。
"""

import os
import re
import uuid
import logging
import threading
from typing import Dict, List, Tuple, Callable, Optional
from collections import defaultdict

import openpyxl

from config import SKILL_DIR, now_cst
from skill_loader_service import load_skills

logger = logging.getLogger(__name__)


# ================= レビュー番号（スキルセットバッチ） =================

def generate_review_number() -> str:
    """スキルセットバッチ用のレビュー番号を生成する（他ユーザーとの同時作成でも衝突しない）"""
    return "R" + now_cst().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:4]


def batch_dir_for(review_number: str) -> str:
    """レビュー番号に対応するバッチディレクトリのパス"""
    return os.path.join(SKILL_DIR, review_number)

# ================= 定数 =================
# レコード1件あたりのプロンプト内文字数上限（トークン保護）
MAX_RECORD_CHARS = 600
# 1カテゴリあたりプロンプトに載せる最大レコード数
MAX_RECORDS_PER_CATEGORY = 120

# 対策(Countermeasure)列の「驳回信号」キーワード（誤指摘事例の抽出用）
REJECT_SIGNAL_KEYWORDS = (
    '問題ありません', '問題はありません', '問題無し',
    '再起動してからでないと', '反映されない',
    '装置の制限により', '仕様によると', '仕様では',
    '変更可能なはず', 'と思います', 'ではないでしょうか',
)


# ================= ReviewRecord 解析 =================

def parse_review_records(file_paths: List[str]) -> Tuple[Dict[str, List[Dict]], List[str]]:
    """
    ReviewRecord Excel群を解析し、原因区分ごとにレコードを分组する
    （generate_csv_by_cause.py と同じロジック）

    Args:
        file_paths: 保存済みReviewRecord Excelのパスリスト

    Returns:
        (category_data, errors)
        category_data: {原因区分: [{observation, countermeasure, source}, ...]}
        errors: 解析に失敗したファイル名のリスト
    """
    category_data: Dict[str, List[Dict]] = defaultdict(list)
    errors: List[str] = []

    for fp in file_paths:
        fname = os.path.basename(fp)
        found_any = False
        try:
            wb = openpyxl.load_workbook(fp, data_only=True)
            for sn in wb.sheetnames:
                ws = wb[sn]
                header_row = obs_col = cause_col = counter_col = None
                # タイトル行検索（前10行×前20列）
                for row_idx in range(1, min(10, ws.max_row + 1) + 1):
                    for col_idx in range(1, min(20, ws.max_column) + 1):
                        val = ws.cell(row=row_idx, column=col_idx).value
                        if val and isinstance(val, str):
                            if '指摘' in val and 'Observation' in val and obs_col is None:
                                obs_col = col_idx
                                header_row = row_idx
                            if '原因区分' in val and 'Cause Category' in val:
                                cause_col = col_idx
                            if '対策' in val and 'Countermeasure' in val:
                                counter_col = col_idx
                if not all([header_row, obs_col, cause_col, counter_col]):
                    continue
                found_any = True
                # データ行読み込み
                for row_idx in range(header_row + 1, ws.max_row + 1):
                    cause_val = ws.cell(row=row_idx, column=cause_col).value
                    obs_val = ws.cell(row=row_idx, column=obs_col).value
                    counter_val = ws.cell(row=row_idx, column=counter_col).value
                    if not cause_val or not obs_val:
                        continue
                    category_data[str(cause_val).strip()].append({
                        'observation': str(obs_val).strip(),
                        'countermeasure': str(counter_val or '').strip(),
                        'source': f"[{fname}][{sn}]",
                    })
            wb.close()
            if not found_any:
                errors.append(f"{fname}: 「指摘/原因区分/対策」の列が見つかりません")
        except Exception as e:
            errors.append(f"{fname}: {e}")

    return dict(category_data), errors


# ================= 原因区分 → 英語名変換 =================

# 既知の原因区分の英語パート（「日文・English」形式の後半を使う）
def cause_to_english(cause_category: str) -> str:
    """原因区分からskillファイル名用の英語名を生成する"""
    if '・' in cause_category:
        en = cause_category.split('・', 1)[1].strip()
    elif '-' in cause_category and re.search(r'[A-Za-z]', cause_category):
        # 「内容確認 - Contents Confirmation」等
        parts = [p.strip() for p in cause_category.split('-')]
        en = parts[-1] if re.search(r'[A-Za-z]', parts[-1]) else cause_category
    else:
        en = cause_category
    # 英語以外の文字・記号を除去してsnake_case化
    en = re.sub(r'[（）()・,./\s]+', '_', en)
    en = re.sub(r'[^A-Za-z0-9_]', '', en)
    en = re.sub(r'_+', '_', en).strip('_').lower()
    return en or 'category'


def _truncate(text: str, limit: int) -> str:
    if len(text) <= limit:
        return text
    return text[:limit] + "…"


# ================= LLMプロンプト構築 =================

def _pattern_count_rule(n: int) -> str:
    if n > 30:
        return "8〜10個"
    if n >= 10:
        return "5〜9個"
    if n >= 5:
        return "3〜5個"
    return "1〜3個"


def _build_skill_generation_prompt(cause_category: str, records: List[Dict],
                                   source_files: List[str]) -> Tuple[str, str]:
    """skill生成用の(system, user)プロンプトを構築する"""
    n = len(records)
    target_doc = _infer_target_document(source_files)

    # レコードをプロンプト用に整形（長さ制限）
    lines = []
    for i, r in enumerate(records[:MAX_RECORDS_PER_CATEGORY], 1):
        obs = _truncate(r['observation'].replace('\n', ' '), MAX_RECORD_CHARS)
        counter = _truncate(r['countermeasure'].replace('\n', ' '), MAX_RECORD_CHARS)
        lines.append(f"### 指摘事例{i}\n- 指摘: {obs}\n- 対策(開発側応答): {counter or '（応答なし）'}")
    records_text = "\n".join(lines)
    if n > MAX_RECORDS_PER_CATEGORY:
        records_text += f"\n（※他{n - MAX_RECORDS_PER_CATEGORY}件は省略）"
        n = MAX_RECORDS_PER_CATEGORY

    reject_kw = ' / '.join(REJECT_SIGNAL_KEYWORDS[:6])

    system_prompt = """あなたはレビュースキル作成の専門家です。過去のレビュー指摘記録（ReviewRecord）から、
検出パターンを归纳し、AIレビュー用のskill markdownファイルを生成します。

出力は必ず「YAML frontmatter + 本文」のskill markdownのみ。説明文やコードブロック囲み（```）は一切出力しないこと。

skill markdownの構造（8部構成、この順序で必ず全て含める）:
---
name: review-skill-<英語名>
description: "<何の文書の、どの原因区分の、どんな問題を検出するskillか。誤指摘防止対策を含む旨>"
version: "1.0"
category: review
cause_category: "<与えられた原因区分をそのまま>"
source_data: "ReviewRecord（アップロードファイル）"
target_document: "<対象文書>"
---

# <対象文書タイプ>レビュースキル：<原因区分>

## スキルの目的
（対象文書のドメイン特点、この原因区分の定義、他カテゴリとの区別：「記載抜け」=記載の不在/「記述ミス」=書き間違い/「内容確認」=記載はあるが内容に疑問/「テスト結果報告の不備」=報告形式・網羅性の問題、本スキルの頻出問題点）

## 検出対象となる問題パターン
（パターンごとに以下4項目を必ず含める:
### パターンX：<名称>
**定義**: ...
**検出方法**: （確認ポイントを箇条書き3つ以上）
**具体例（過去の指摘事例）**: （与えられた指摘記録から実際の文言を「」で引用、少なくとも1件）
**指摘テンプレート**: （指摘/現状記載/問題点/対応要求 のテンプレート））

## 精准指摘対策（誤指摘防止）
（以下の通用6対策に加え、対策列に「問題ありません」「〜のため」「仕様によると」等の説明・驳回応答があった事例は
【実例・誤指摘ケース】として「誤指摘の内容/開発側の説明/判定/指摘しない条件」形式で埋め込む。
さらに最後に「対策N：確信度に応じた指摘トーンの使い分け」（確定した問題→断定、仕様確認要→確認質問、装置制限→トーンダウン）を追加）
通用6対策: 1.記載の存在/不在確認 2.テスト要件との整合性/機種固有仕様の考慮 3.T.B.D.の取り扱い 4.意図的表現/代替形式の考慮 5.妥当性判断基準 6.指摘の優先度付け(High/Medium/Low)

## レビュー実施手順
（1.帳票構造の把握 → 各パターンの確認 → 精准指摘対策の適用 → 指摘事項の整理、番号付きリスト）

## 出力フォーマット
（指摘事項一覧テーブル: No./パターン/該当箇所/指摘内容/重要度、各指摘の詳細、サマリ）

## 注意事項
（他カテゴリとの区別、各パターンの注意点、精准指摘対策必須適用の強調）"""

    user_prompt = f"""以下の過去レビュー指摘記録から、「{cause_category}」のreview skill markdownを生成してください。

【対象文書】: {target_doc}
【原因区分】: {cause_category}
【指摘記録数】: {n}件
【パターン数の目安】: 記録数に応じて{_pattern_count_rule(n)}のパターンを抽出（類似事例を归纳し、パターン間の重複を避ける）

【指摘記録（指摘=レビュー側が指摘した内容、対策=開発側の応答）】:
{records_text}

【生成上の注意】:
1. 具体例には上記の実際の指摘文言を引用すること（改変しすぎない）
2. 対策(開発側応答)に以下のキーワードを含む事例は「問題なしと説明された=誤指摘の可能性」なので、
   精准指摘対策の【実例・誤指摘ケース】として必ず埋め込むこと: {reject_kw}
3. cause_category は「{cause_category}」を一字一句そのまま使うこと（AIレビュー時の分類キーになる）
4. 日本語で作成すること"""

    return system_prompt, user_prompt


def _infer_target_document(source_files: List[str]) -> str:
    """ReviewRecordファイル名から対象文書名を推定する"""
    if not source_files:
        return "対象レビュー文書"
    names = []
    for f in source_files:
        base = os.path.splitext(os.path.basename(f))[0]
        base = re.sub(r'^rec\d+_', '', base)  # 保存時の連番プレフィックス除去
        base = re.sub(r'^【[^】]*】', '', base)  # 【管理L5】等のプレフィックス除去
        base = base.replace('ReviewRecord', '').replace('Review Record', '').strip('_－- ')
        if base:
            names.append(base)
    return ' / '.join(names[:3]) if names else "対象レビュー文書"


# ================= LLM出力の後処理 =================

def _clean_llm_skill_output(raw: str, cause_category: str, source_files: List[str]) -> Optional[str]:
    """LLM出力をskill markdownとして整形する（囲み除去・frontmatter補完）"""
    text = raw.strip()
    # ```markdown ... ``` 囲みを除去
    m = re.match(r'^```(?:markdown|md)?\s*\n(.*)\n?```\s*$', text, re.DOTALL)
    if m:
        text = m.group(1).strip()
    # 先頭の説明文を除去して frontmatter から始まるようにする
    idx = text.find('---')
    if idx > 0:
        text = text[idx:]
    # frontmatterが無い場合は補完
    if not re.match(r'^---\s*\n', text):
        en = cause_to_english(cause_category)
        target = _infer_target_document(source_files)
        frontmatter = (
            "---\n"
            f"name: review-skill-{en}\n"
            f"description: \"ReviewRecordから自動生成されたレビュースキル: {cause_category}\"\n"
            "version: \"1.0\"\n"
            "category: review\n"
            f"cause_category: \"{cause_category}\"\n"
            "source_data: \"ReviewRecord（アップロードファイル）\"\n"
            f"target_document: \"{target}\"\n"
            "---\n\n"
        )
        text = frontmatter + text
    else:
        # frontmatter内のcause_categoryを正しい値に保証
        def _fix_cause(m2):
            return f'cause_category: "{cause_category}"'
        if re.search(r'^cause_category:', text, re.MULTILINE):
            text = re.sub(r'^cause_category:.*$', _fix_cause, text, count=1, flags=re.MULTILINE)
        else:
            text = text.replace('---\n', f'---\ncause_category: "{cause_category}"\n', 1)
    # 本文が極端に短い場合は失敗とみなす
    if len(text) < 500:
        return None
    return text


# ================= Skill生成メインフロー =================

def generate_skills_from_records(llm_service, file_paths: List[str],
                                 progress_callback: Callable = None,
                                 cancel_event: threading.Event = None,
                                 review_number: str = None,
                                 output_dir: str = None) -> Dict:
    """
    ReviewRecord Excel群からskillsを生成するメインフロー
    生成されたskillは SKILL_DIR/<レビュー番号>/ に保存される（既存バッチには影響しない）

    Args:
        llm_service: LLMServiceインスタンス（_call_llmを持つ）
        file_paths: 保存済みReviewRecord Excelのパスリスト
        progress_callback: (event_type: str, payload: Dict) を受け取る進捗コールバック
        cancel_event: キャンセルイベント
        review_number: スキルセットのレビュー番号（None時はこの関数内で採番）
        output_dir: 出力先ディレクトリ（指定時は review_number のバッチ直下ではなく
                    ここに保存する。ReviewRecordごとにサブディレクトリを分ける場合に使用）

    Returns:
        {review_number, categories: [...], skills: [{cause_category, filename, chars}], errors: [...]}
    """

    def _notify(evt, payload):
        if progress_callback:
            try:
                progress_callback(evt, payload)
            except Exception:
                pass

    if not review_number:
        review_number = generate_review_number()
    batch_dir = output_dir or batch_dir_for(review_number)

    result = {"review_number": review_number, "categories": [], "skills": [], "errors": []}

    # ---- 1. ReviewRecord解析 ----
    _notify("status", {"message": "ReviewRecordを解析中..."})
    category_data, parse_errors = parse_review_records(file_paths)
    result["errors"].extend(parse_errors)
    if not category_data:
        return result
    categories = sorted(category_data.keys(), key=lambda c: -len(category_data[c]))
    result["categories"] = [{"name": c, "count": len(category_data[c])} for c in categories]
    _notify("parse_done", {"categories": result["categories"]})

    # ---- 2. バッチディレクトリ作成（レビュー番号ごとに独立、上書きなし） ----
    os.makedirs(batch_dir, exist_ok=True)
    _notify("status", {"message": f"スキルセット {review_number} を作成中..."})

    # ---- 3. カテゴリごとにLLMでskill生成 ----
    total = len(categories)
    for i, cause in enumerate(categories):
        if cancel_event is not None and cancel_event.is_set():
            result["errors"].append("キャンセルされました")
            break
        records = category_data[cause]
        _notify("category_start", {"category": cause, "index": i, "total": total, "count": len(records)})
        try:
            system_prompt, user_prompt = _build_skill_generation_prompt(cause, records, file_paths)
            completion = llm_service._call_llm(
                system_prompt, user_prompt,
                label=f"skill生成:{cause[:30]}", thinking_enabled=True,
            )
            raw = llm_service._get_response_content(completion, f"skill:{cause[:20]}")
            skill_md = _clean_llm_skill_output(raw, cause, file_paths)
            if not skill_md:
                result["errors"].append(f"{cause}: 生成結果が短すぎます（再試行してください）")
                _notify("category_error", {"category": cause, "error": "生成結果が短すぎます"})
                continue
            # 保存（バッチディレクトリ内）
            en = cause_to_english(cause)
            fname = f"skill_generated_{en}.md"
            fpath = os.path.join(batch_dir, fname)
            with open(fpath, 'w', encoding='utf-8') as f:
                f.write(skill_md)
            result["skills"].append({
                "cause_category": cause, "filename": fname,
                "chars": len(skill_md), "records": len(records),
            })
            _notify("category_complete", {
                "category": cause, "filename": fname,
                "chars": len(skill_md), "records": len(records),
                "index": i, "total": total,
            })
        except Exception as e:
            logger.error(f"skill生成に失敗 ({cause}): {e}")
            msg = f"{cause}: skill生成中にエラーが発生しました"
            result["errors"].append(msg)
            _notify("category_error", {"category": cause, "error": "skill生成中にエラーが発生しました"})

    return result


def verify_generated_skills(batch_dir: str) -> Tuple[int, List[str]]:
    """生成されたskillが正しくロードできるか検証する

    Args:
        batch_dir: 検証するバッチディレクトリ

    Returns:
        (ロード成功数, cause_categoryリスト)
    """
    skills = load_skills(batch_dir)
    return len(skills), [s.cause_category for s in skills]