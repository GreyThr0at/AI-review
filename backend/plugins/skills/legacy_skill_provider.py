#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
旧版 review_skills/R* 临时批次兼容加载与在线 ReviewRecord 自动生成 Skill 服务。
完整保留 V1 在线生成临时 Skill 与链式审查能力，不修改持久化 domain_skills/ 目录。
"""

import logging
import os
import re
import threading
import uuid
from collections import defaultdict
from typing import Callable, Dict, List, Optional, Tuple

import openpyxl

from backend.config import REVIEW_SKILLS_DIR, now_cst
from backend.contracts import DomainSkillPack
from backend.core.llm_client import LLMClient

logger = logging.getLogger(__name__)

MAX_RECORD_CHARS = 600
MAX_RECORDS_PER_CATEGORY = 120

REJECT_SIGNAL_KEYWORDS = (
    "問題ありません",
    "問題はありません",
    "問題無し",
    "再起動してからでないと",
    "反映されない",
    "装置の制限により",
    "仕様によると",
    "仕様では",
    "変更可能なはず",
    "と思います",
    "ではないでしょうか",
)


def generate_review_number() -> str:
    """生成全局唯一レビュー番号（例: R20261222_225500_ab12）。"""
    return "R" + now_cst().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:4]


def batch_dir_for(review_number: str, skill_dir: str = REVIEW_SKILLS_DIR) -> str:
    return os.path.join(skill_dir, review_number)


def find_skill_batches(skill_dir: str = REVIEW_SKILLS_DIR) -> List[str]:
    if not os.path.isdir(skill_dir):
        return []
    batches = [
        d for d in os.listdir(skill_dir)
        if d.startswith("R") and os.path.isdir(os.path.join(skill_dir, d))
    ]
    return sorted(batches, reverse=True)


def _extract_yaml_value(yaml_str: str, key: str) -> str:
    pattern = rf'{key}:\s*"?([^"\n]*)"?'
    match = re.search(pattern, yaml_str)
    if match:
        val = match.group(1).strip()
        if (val.startswith('"') and val.endswith('"')) or (val.startswith("'") and val.endswith("'")):
            val = val[1:-1]
        return val
    return ""


def _parse_legacy_skill_md(file_path: str) -> Optional[DomainSkillPack]:
    with open(file_path, "r", encoding="utf-8") as fh:
        raw = fh.read()
    m = re.match(r"^---\s*\n(.*?)\n---\s*\n", raw, re.DOTALL)
    if not m:
        return None
    fm = m.group(1)
    body = raw[m.end() :].strip()
    cause_category = _extract_yaml_value(fm, "cause_category")
    if not cause_category:
        return None
    name = _extract_yaml_value(fm, "name") or os.path.splitext(os.path.basename(file_path))[0]
    desc = _extract_yaml_value(fm, "description") or ""
    return DomainSkillPack(
        domain_id=name,
        display_name=cause_category,
        description=desc,
        keywords=[],
        allowed_causes=[cause_category],
        skill_markdown=body,
        is_legacy_cause_skill=True,
        legacy_cause_category=cause_category,
    )


def load_legacy_skills(batch_dir: str) -> List[DomainSkillPack]:
    skills: List[DomainSkillPack] = []
    if not os.path.isdir(batch_dir):
        return skills
    for md_file in sorted(f for f in os.listdir(batch_dir) if f.endswith(".md")):
        fpath = os.path.join(batch_dir, md_file)
        try:
            pack = _parse_legacy_skill_md(fpath)
            if pack:
                skills.append(pack)
        except Exception as exc:
            logger.error("解析旧版 skill 失败 (%s): %s", fpath, exc)
    return skills


def load_latest_legacy_skills(skill_dir: str = REVIEW_SKILLS_DIR) -> Tuple[List[DomainSkillPack], Optional[str]]:
    for batch in find_skill_batches(skill_dir):
        packs = load_legacy_skills(os.path.join(skill_dir, batch))
        if packs:
            return packs, batch
    return [], None


def parse_review_records(file_paths: List[str]) -> Tuple[Dict[str, List[Dict[str, str]]], List[str]]:
    """解析 ReviewRecord Excel（指摘/Observation、原因区分/Cause Category、対策/Countermeasure 三列）。"""
    category_data: Dict[str, List[Dict[str, str]]] = defaultdict(list)
    errors: List[str] = []

    for fp in file_paths:
        fname = os.path.basename(fp)
        found_any = False
        try:
            wb = openpyxl.load_workbook(fp, data_only=True)
            try:
                for sn in wb.sheetnames:
                    ws = wb[sn]
                    header_row = obs_col = cause_col = counter_col = None
                    for row_idx in range(1, min(10, (ws.max_row or 0)) + 1):
                        for col_idx in range(1, min(20, (ws.max_column or 0)) + 1):
                            val = ws.cell(row=row_idx, column=col_idx).value
                            if val and isinstance(val, str):
                                if "指摘" in val and "Observation" in val and obs_col is None:
                                    obs_col = col_idx
                                    header_row = row_idx
                                if "原因区分" in val and "Cause Category" in val:
                                    cause_col = col_idx
                                if "対策" in val and "Countermeasure" in val:
                                    counter_col = col_idx
                    if not all([header_row, obs_col, cause_col, counter_col]):
                        continue
                    found_any = True
                    for row_idx in range(header_row + 1, (ws.max_row or 0) + 1):
                        cause_val = ws.cell(row=row_idx, column=cause_col).value
                        obs_val = ws.cell(row=row_idx, column=obs_col).value
                        counter_val = ws.cell(row=row_idx, column=counter_col).value
                        if not cause_val or not obs_val:
                            continue
                        category_data[str(cause_val).strip()].append(
                            {
                                "observation": str(obs_val).strip(),
                                "countermeasure": str(counter_val or "").strip(),
                                "source": f"[{fname}][{sn}]",
                            }
                        )
            finally:
                wb.close()
            if not found_any:
                errors.append(f"{fname}: 「指摘/原因区分/対策」の列が見つかりません")
        except Exception as exc:
            errors.append(f"{fname}: {exc}")

    return dict(category_data), errors


def cause_to_english(cause_category: str) -> str:
    if "・" in cause_category:
        en = cause_category.split("・", 1)[1].strip()
    elif "-" in cause_category and re.search(r"[A-Za-z]", cause_category):
        parts = [p.strip() for p in cause_category.split("-")]
        en = parts[-1] if re.search(r"[A-Za-z]", parts[-1]) else cause_category
    else:
        en = cause_category
    en = re.sub(r"[（）()・,./\s]+", "_", en)
    en = re.sub(r"[^A-Za-z0-9_]", "", en)
    en = re.sub(r"_+", "_", en).strip("_").lower()
    return en or "category"


def _truncate(text: str, limit: int) -> str:
    return text if len(text) <= limit else text[:limit] + "…"


def _clean_llm_skill_output(raw: str, cause_category: str, target_doc: str) -> Optional[str]:
    text = (raw or "").strip()
    m = re.match(r"^```(?:markdown|md)?\s*\n(.*)\n?```\s*$", text, re.DOTALL)
    if m:
        text = m.group(1).strip()
    idx = text.find("---")
    if idx > 0:
        text = text[idx:]
    if not re.match(r"^---\s*\n", text):
        en = cause_to_english(cause_category)
        fm = (
            "---\n"
            f"name: review-skill-{en}\n"
            f'description: "ReviewRecordから自動生成されたレビュースキル: {cause_category}"\n'
            'version: "1.0"\n'
            "category: review\n"
            f'cause_category: "{cause_category}"\n'
            f'target_document: "{target_doc}"\n'
            "---\n\n"
        )
        text = fm + text
    elif re.search(r"^cause_category:", text, re.MULTILINE):
        text = re.sub(
            r"^cause_category:.*$",
            lambda _: f'cause_category: "{cause_category}"',
            text,
            count=1,
            flags=re.MULTILINE,
        )
    else:
        text = text.replace("---\n", f'---\ncause_category: "{cause_category}"\n', 1)
    return text if len(text) >= 200 else None


def generate_skills_from_records(
    llm_client: LLMClient,
    file_paths: List[str],
    progress_callback: Optional[Callable] = None,
    cancel_event: Optional[threading.Event] = None,
    review_number: Optional[str] = None,
    output_dir: Optional[str] = None,
) -> Dict:
    """兼容 V1 网页上传 ReviewRecord 在线生成临时批次 Skill 的主流程。"""

    def _notify(evt: str, payload: Dict) -> None:
        if progress_callback:
            try:
                progress_callback(evt, payload)
            except Exception:
                pass

    if not review_number:
        review_number = generate_review_number()
    batch_dir = output_dir or batch_dir_for(review_number)
    result: Dict = {"review_number": review_number, "categories": [], "skills": [], "errors": []}

    _notify("status", {"message": "ReviewRecordを解析中..."})
    category_data, parse_errors = parse_review_records(file_paths)
    result["errors"].extend(parse_errors)
    if not category_data:
        return result

    categories = sorted(category_data.keys(), key=lambda c: -len(category_data[c]))
    result["categories"] = [{"name": c, "count": len(category_data[c])} for c in categories]
    _notify("parse_done", {"categories": result["categories"]})

    os.makedirs(batch_dir, exist_ok=True)
    target_doc = " / ".join(os.path.splitext(os.path.basename(f))[0] for f in file_paths[:3]) or "対象文書"
    reject_kw = " / ".join(REJECT_SIGNAL_KEYWORDS[:6])

    total = len(categories)
    for i, cause in enumerate(categories):
        if cancel_event is not None and cancel_event.is_set():
            result["errors"].append("キャンセルされました")
            break
        records = category_data[cause]
        _notify("category_start", {"category": cause, "index": i, "total": total, "count": len(records)})
        try:
            lines = []
            for idx, rec in enumerate(records[:MAX_RECORDS_PER_CATEGORY], start=1):
                obs = _truncate(rec["observation"].replace("\n", " "), MAX_RECORD_CHARS)
                ctr = _truncate(rec["countermeasure"].replace("\n", " "), MAX_RECORD_CHARS)
                lines.append(f"### 指摘事例{idx}\n- 指摘: {obs}\n- 対策: {ctr or '（応答なし）'}")
            sys_prompt = (
                "あなたはレビュースキル作成の専門家です。YAML frontmatter + 本文のskill markdownのみを出力してください。"
                "検出パターンと誤指摘防止対策を日本語で記述すること。"
            )
            user_prompt = (
                f"【対象文書】: {target_doc}\n【原因区分】: {cause}\n"
                f"対策に「{reject_kw}」を含む事例は誤指摘防止の免責ケースとして含めること。\n\n"
                + "\n".join(lines)
            )
            call_res = llm_client.call_raw(
                system_prompt=sys_prompt,
                user_prompt=user_prompt,
                label=f"legacy_skill:{cause[:24]}",
                thinking_enabled=True,
                cancel_event=cancel_event,
            )
            skill_md = _clean_llm_skill_output(call_res.content or "", cause, target_doc)
            if not skill_md:
                result["errors"].append(f"{cause}: 生成結果が短すぎます")
                _notify("category_error", {"category": cause, "error": "生成結果が短すぎます"})
                continue
            fname = f"skill_generated_{cause_to_english(cause)}.md"
            fpath = os.path.join(batch_dir, fname)
            with open(fpath, "w", encoding="utf-8") as fh:
                fh.write(skill_md)
            result["skills"].append(
                {
                    "cause_category": cause,
                    "filename": fname,
                    "chars": len(skill_md),
                    "records": len(records),
                }
            )
            _notify(
                "category_complete",
                {
                    "category": cause,
                    "filename": fname,
                    "chars": len(skill_md),
                    "records": len(records),
                    "index": i,
                    "total": total,
                },
            )
        except Exception as exc:
            logger.error("旧版 skill 生成失败 (%s): %s", cause, exc)
            result["errors"].append(f"{cause}: skill生成中にエラーが発生しました")
            _notify("category_error", {"category": cause, "error": "skill生成中にエラーが発生しました"})

    return result


def verify_generated_skills(batch_dir: str) -> Tuple[int, List[str]]:
    packs = load_legacy_skills(batch_dir)
    return len(packs), [p.legacy_cause_category or p.display_name for p in packs]
