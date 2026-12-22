#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
T18 管理员离线 CLI 工具（一）：SVN 历史三件套差分锚定对齐入库器。
支持：
1. 三件套精确模式：修改前 SWRA.xlsx + ReviewRecord.xlsx + 修改后 SWRA.xlsx（单元格级 Diff 定位真实改动行）；
2. 双文件兼容退化模式：无修改前版本时，仅凭 ReviewRecord.xlsx + 修改后 SWRA.xlsx 做锚点与词面匹配对齐；
3. 批量清单元模式：--manifest batch.json 一次对齐整个 Domain 历史库。

严格遵循 docs/DESIGN.md 第 2.4 节 `svn_aligned_samples` 表结构与第 3.3 节离线对齐规范。
"""

import argparse
import hashlib
import json
import logging
import os
import re
import sys
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

from backend.config import DB_PATH, now_cst
from backend.contracts import DocumentParseResult, ParsedChunk
from backend.database import DatabaseManager
from backend.plugins.parsers.swra_openpyxl_parser import SWRAOpenpyxlParser

logger = logging.getLogger(__name__)

REJECT_SIGNAL_KEYWORDS: Tuple[str, ...] = (
    "対応不要",
    "修正不要",
    "仕様通り",
    "問題なし",
    "誤指摘",
    "対象外",
    "不要",
    "却下",
    "仕様のため",
)

EXTERNAL_UNREVIEWABLE_KEYWORDS: Tuple[str, ...] = (
    "上位仕様",
    "SYSRA",
    "HW仕様",
    "ハードウェア仕様",
    "回路図",
    "実機",
    "別ファイル",
    "他文書",
    "メール",
    "口頭",
    "議事録",
)

CROSS_ROW_KEYWORDS: Tuple[str, ...] = (
    "重複",
    "不整合",
    "別シート",
    "他シート",
    "他行",
    "整合性",
    "全体で統一",
    "網羅",
    "欠番",
    "一致していない",
    "矛盾",
)


@dataclass
class HistoricalReviewItem:
    index: int
    location_hint: str
    observation: str
    cause_category: str
    countermeasure: str
    is_rejected_by_dev: bool


@dataclass
class CellDiff:
    sheet_name: str
    row: int
    col: int
    coord: str
    before_val: str
    after_val: str


def _cell_text(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def parse_review_record_excel(record_path: str) -> List[HistoricalReviewItem]:
    """解析历史 ReviewRecord.xlsx（兼容官方【管理L5】RecordList 及常见简化指摘票）。"""
    if not os.path.exists(record_path):
        raise FileNotFoundError(f"ReviewRecord 文件不存在: {record_path}")

    wb = openpyxl.load_workbook(record_path, data_only=True)
    items: List[HistoricalReviewItem] = []
    try:
        # 优先选择名为 RecordList / 指摘 的工作表，否则遍历全部可见表
        target_sheets = [
            ws
            for ws in wb.worksheets
            if ws.sheet_state == "visible" and any(k in ws.title.lower() for k in ("record", "指摘", "review"))
        ]
        if not target_sheets:
            target_sheets = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]

        for ws in target_sheets:
            header_row = None
            col_map: Dict[str, int] = {}

            for r in range(1, min(ws.max_row or 0, 25) + 1):
                row_vals = [_cell_text(ws.cell(row=r, column=c).value) for c in range(1, (ws.max_column or 0) + 1)]
                joined = " ".join(row_vals).lower()
                if any(k in joined for k in ("指摘", "observation", "description", "内容")) and (
                    any(k in joined for k in ("原因", "cause", "対策", "対応", "countermeasure", "場所", "location", "箇所"))
                ):
                    header_row = r
                    for c_idx, txt in enumerate(row_vals, start=1):
                        tl = txt.lower()
                        if not tl:
                            continue
                        if "observation" not in col_map and any(k in tl for k in ("指摘内容", "observation", "description", "指摘事項", "問題点")):
                            col_map["observation"] = c_idx
                        elif "location" not in col_map and any(k in tl for k in ("場所", "箇所", "location", "シート", "行番号", "対象")):
                            col_map["location"] = c_idx
                        elif "cause" not in col_map and any(k in tl for k in ("原因区分", "cause", "カテゴリ", "category", "分類")):
                            col_map["cause"] = c_idx
                        elif "countermeasure" not in col_map and any(
                            k in tl for k in ("対応", "対策", "処置", "countermeasure", "suggestion", "回答", "修正内容")
                        ):
                            col_map["countermeasure"] = c_idx
                        elif "status" not in col_map and any(k in tl for k in ("ステータス", "status", "判定", "結果", "採否")):
                            col_map["status"] = c_idx
                    break

            if header_row is None or "observation" not in col_map:
                continue

            for r in range(header_row + 1, (ws.max_row or 0) + 1):
                obs = _cell_text(ws.cell(row=r, column=col_map["observation"]).value)
                if not obs or len(obs) < 2:
                    continue
                loc = _cell_text(ws.cell(row=r, column=col_map["location"]).value) if "location" in col_map else ""
                cause = _cell_text(ws.cell(row=r, column=col_map["cause"]).value) if "cause" in col_map else "未分類"
                cm = _cell_text(ws.cell(row=r, column=col_map["countermeasure"]).value) if "countermeasure" in col_map else ""
                st = _cell_text(ws.cell(row=r, column=col_map["status"]).value) if "status" in col_map else ""

                reject_probe = f"{cm} {st}"
                is_rej = any(kw in reject_probe for kw in REJECT_SIGNAL_KEYWORDS)

                items.append(
                    HistoricalReviewItem(
                        index=len(items) + 1,
                        location_hint=loc,
                        observation=obs,
                        cause_category=cause or "未分類",
                        countermeasure=cm,
                        is_rejected_by_dev=is_rej,
                    )
                )
            if items:
                break
    finally:
        wb.close()

    return items


def compute_workbook_cell_diffs(before_path: str, after_path: str) -> Dict[str, List[CellDiff]]:
    """计算修改前与修改后 SWRA 工作簿的单元格级差分坐标池（仅扫描可见 Sheet 与可见行）。"""
    wb_b = openpyxl.load_workbook(before_path, data_only=True)
    wb_a = openpyxl.load_workbook(after_path, data_only=True)
    diffs: Dict[str, List[CellDiff]] = {}
    try:
        visible_b = {ws.title: ws for ws in wb_b.worksheets if ws.sheet_state == "visible"}
        visible_a = {ws.title: ws for ws in wb_a.worksheets if ws.sheet_state == "visible"}

        all_titles = list(dict.fromkeys(list(visible_b.keys()) + list(visible_a.keys())))
        for title in all_titles:
            ws_b = visible_b.get(title)
            ws_a = visible_a.get(title)
            max_r = max(ws_b.max_row if ws_b else 0, ws_a.max_row if ws_a else 0)
            max_c = max(ws_b.max_column if ws_b else 0, ws_a.max_column if ws_a else 0)
            sheet_diffs: List[CellDiff] = []

            for r in range(1, max_r + 1):
                b_hidden = bool(ws_b and r in ws_b.row_dimensions and ws_b.row_dimensions[r].hidden)
                a_hidden = bool(ws_a and r in ws_a.row_dimensions and ws_a.row_dimensions[r].hidden)
                if b_hidden and a_hidden:
                    continue
                for c in range(1, max_c + 1):
                    vb = _cell_text(ws_b.cell(row=r, column=c).value) if ws_b else ""
                    va = _cell_text(ws_a.cell(row=r, column=c).value) if ws_a else ""
                    if vb != va:
                        sheet_diffs.append(
                            CellDiff(
                                sheet_name=title,
                                row=r,
                                col=c,
                                coord=f"{get_column_letter(c)}{r}",
                                before_val=vb,
                                after_val=va,
                            )
                        )
            if sheet_diffs:
                diffs[title] = sheet_diffs
    finally:
        wb_b.close()
        wb_a.close()
    return diffs


def _extract_tokens(text: str) -> Set[str]:
    """抽取日文词块/英文标识符/要件ID用于词面重合度计算。"""
    if not text:
        return set()
    raw = re.findall(r"[A-Za-z0-9_\-]{2,}|[\u3040-\u30ff\u4e00-\u9fff]{2,}", text)
    tokens: Set[str] = set()
    for t in raw:
        tl = t.lower()
        tokens.add(tl)
        # 对较长日文串切 2-gram 提升子串召回
        if len(tl) > 4 and re.search(r"[\u3040-\u30ff\u4e00-\u9fff]", tl):
            for i in range(0, min(len(tl) - 1, 24)):
                tokens.add(tl[i : i + 2])
    return tokens


def _extract_row_hints(text: str) -> Set[int]:
    rows: Set[int] = set()
    for m in re.finditer(r"(?:行\s*(\d+)|(\d+)\s*行|[RrLl](\d+)|\b[A-Z]{1,3}(\d{1,5})\b)", text or ""):
        for g in m.groups():
            if g and g.isdigit():
                val = int(g)
                if 1 <= val <= 50000:
                    rows.add(val)
    return rows


def _classify_check_scope(item: HistoricalReviewItem, matched_diffs: Sequence[CellDiff]) -> str:
    probe = f"{item.observation} {item.countermeasure}"
    if any(kw in probe for kw in EXTERNAL_UNREVIEWABLE_KEYWORDS) and not matched_diffs:
        return "external_unreviewable"
    if any(kw in probe for kw in CROSS_ROW_KEYWORDS):
        return "cross_row"
    unique_rows = sorted({d.row for d in matched_diffs})
    if len(unique_rows) >= 3 and (unique_rows[-1] - unique_rows[0]) >= 4:
        return "cross_row"
    return "single_row"


def _find_after_chunk_html(after_res: Optional[DocumentParseResult], target_chunk: ParsedChunk) -> str:
    if after_res is None or not after_res.chunks:
        return ""
    same_sheet = [c for c in after_res.chunks if c.sheet_name == target_chunk.sheet_name]
    if not same_sheet:
        return ""
    best = same_sheet[0]
    best_overlap = -1
    for c in same_sheet:
        ov = min(c.excel_row_end, target_chunk.excel_row_end) - max(c.excel_row_start, target_chunk.excel_row_start)
        if ov > best_overlap:
            best_overlap = ov
            best = c
    return best.text_content


def align_triplet_to_db(
    domain_id: str,
    record_path: str,
    after_path: str,
    before_path: Optional[str] = None,
    db_path: str = DB_PATH,
    offline_only: bool = True,
    llm_client: Optional[Any] = None,
) -> Dict[str, Any]:
    """
    执行单组 SVN 历史文件（三件套或双文件退化）对齐并 UPSERT 写入 `svn_aligned_samples`。
    """
    db = DatabaseManager(db_path=db_path)
    parser = SWRAOpenpyxlParser()

    has_before = bool(before_path and os.path.exists(before_path))
    if not os.path.exists(after_path):
        raise FileNotFoundError(f"修改后 SWRA 文件不存在: {after_path}")

    items = parse_review_record_excel(record_path)
    if not items:
        return {"inserted": 0, "skipped": 0, "mode": "triplet" if has_before else "dual_fallback", "sample_ids": []}

    primary_path = before_path if has_before else after_path
    assert primary_path is not None
    doc_name = os.path.basename(primary_path)

    primary_res = parser.parse(primary_path, doc_name)
    after_res = parser.parse(after_path, os.path.basename(after_path)) if has_before else primary_res
    diffs_by_sheet = compute_workbook_cell_diffs(before_path, after_path) if has_before else {}

    inserted_ids: List[str] = []
    ts = now_cst().isoformat()

    with db.transaction() as conn:
        for item in items:
            probe_text = f"{item.location_hint} {item.observation} {item.countermeasure}"
            row_hints = _extract_row_hints(f"{item.location_hint} {item.observation}")
            item_tokens = _extract_tokens(probe_text)

            best_chunk: Optional[ParsedChunk] = None
            best_score = -1.0
            best_diffs: List[CellDiff] = []
            scored_candidates: List[Tuple[float, ParsedChunk, List[CellDiff]]] = []

            for ch in primary_res.chunks:
                score = 0.0
                # 1. Sheet 名命中
                if ch.sheet_name and (ch.sheet_name in probe_text or ch.sheet_name.split(".")[-1] in probe_text):
                    score += 0.35

                # 2. 行号锚点命中
                if row_hints:
                    if any(ch.excel_row_start <= rh <= ch.excel_row_end for rh in row_hints):
                        score += 0.35
                    elif any(ch.excel_row_start - 2 <= rh <= ch.excel_row_end + 2 for rh in row_hints):
                        score += 0.20

                # 3. Before/After 单元格级 Diff 命中
                ch_diffs = [
                    d
                    for d in diffs_by_sheet.get(ch.sheet_name, [])
                    if ch.excel_row_start <= d.row <= ch.excel_row_end
                ]
                if ch_diffs:
                    score += 0.25
                    diff_text = " ".join(f"{d.coord} {d.before_val} {d.after_val}" for d in ch_diffs)
                    diff_tokens = _extract_tokens(diff_text)
                    if item_tokens and diff_tokens:
                        diff_ov = len(item_tokens & diff_tokens) / max(1, min(len(item_tokens), 12))
                        score += min(0.35, diff_ov * 0.6)

                # 4. 原表块词面重合
                ch_tokens = _extract_tokens(ch.text_content[:4000])
                if item_tokens and ch_tokens:
                    lex_ov = len(item_tokens & ch_tokens) / max(1, min(len(item_tokens), 15))
                    score += min(0.25, lex_ov * 0.4)

                scored_candidates.append((score, ch, ch_diffs))
                if score > best_score:
                    best_score = score
                    best_chunk = ch
                    best_diffs = ch_diffs

            # 可选 LLM 语义裁决（仅在非 --offline-only 且置信度模糊且传入 llm_client 时触发）
            if not offline_only and llm_client is not None and 0.20 <= best_score < 0.70 and len(scored_candidates) > 1:
                top3 = sorted(scored_candidates, key=lambda x: x[0], reverse=True)[:3]
                try:
                    cand_desc = "\n".join(
                        f"[{idx}] {c.sheet_name} 行{c.excel_row_start}~{c.excel_row_end}: {c.text_content[:400]}"
                        for idx, (_, c, _) in enumerate(top3)
                    )
                    res_obj, _ = llm_client.call_json_with_retry(
                        system_prompt="レビュー指摘に最も一致する候補インデックス(0,1,2)をJSON {\"index\": 0} で返してください。",
                        user_prompt=f"指摘: {item.observation}\n対策: {item.countermeasure}\n候補:\n{cand_desc}",
                        label=f"SVNAlign:{item.index}",
                        expect_list=False,
                    )
                    if isinstance(res_obj, dict) and isinstance(res_obj.get("index"), int):
                        chosen = res_obj["index"]
                        if 0 <= chosen < len(top3):
                            best_score = max(best_score, 0.75)
                            best_chunk = top3[chosen][1]
                            best_diffs = top3[chosen][2]
                except Exception as exc:
                    logger.warning("SVN 对齐 LLM 裁决降级为离线得分: %s", exc)

            if best_chunk is None:
                sheet_name = "不明"
                coord_range = item.location_hint or "不明"
                layout_type = "prose_specification"
                before_html = ""
                after_html = ""
                confidence = 0.0
            else:
                sheet_name = best_chunk.sheet_name
                if best_diffs:
                    coords = [d.coord for d in best_diffs[:10]]
                    coord_range = f"行{best_chunk.excel_row_start}~{best_chunk.excel_row_end} ({','.join(coords)})"
                else:
                    coord_range = f"行{best_chunk.excel_row_start}~{best_chunk.excel_row_end}"
                layout_type = best_chunk.layout_type.value
                before_html = best_chunk.text_content if has_before else ""
                after_html = _find_after_chunk_html(after_res, best_chunk)
                confidence = round(min(1.0, max(0.0, best_score)), 3)

            diff_summary = (
                " | ".join(f"{d.coord}: '{d.before_val[:40]}' -> '{d.after_val[:40]}'" for d in best_diffs[:8])
                if best_diffs
                else ("双文件退化模式(无修改前版本)" if not has_before else "未检测到明确单元格改动")
            )
            check_scope = _classify_check_scope(item, best_diffs)

            sig = f"{domain_id}|{doc_name}|{item.index}|{item.observation[:100]}"
            sample_id = f"SVN-{hashlib.sha1(sig.encode('utf-8')).hexdigest()[:12]}"

            conn.execute(
                """
                INSERT OR REPLACE INTO svn_aligned_samples (
                    sample_id, domain_id, doc_name, sheet_name, coord_range,
                    layout_type, observation, cause_category, countermeasure,
                    is_rejected_by_dev, check_scope, match_confidence,
                    before_html, after_html, diff_summary, atomic_rule_json, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    sample_id,
                    domain_id,
                    doc_name,
                    sheet_name,
                    coord_range,
                    layout_type,
                    item.observation,
                    item.cause_category,
                    item.countermeasure,
                    1 if item.is_rejected_by_dev else 0,
                    check_scope,
                    confidence,
                    before_html,
                    after_html,
                    diff_summary,
                    None,
                    ts,
                ),
            )
            inserted_ids.append(sample_id)

    return {
        "inserted": len(inserted_ids),
        "skipped": 0,
        "mode": "triplet" if has_before else "dual_fallback",
        "sample_ids": inserted_ids,
    }


def _build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="SVN 历史三件套（修改前SWRA + ReviewRecord + 修改后SWRA）差分锚定对齐入库器"
    )
    p.add_argument("--domain", help="目标业务 Domain ID（例如 memory_mgmt）")
    p.add_argument("--before", default=None, help="修改前 SWRA Excel 路径（可选，省略则启用双文件退化对齐）")
    p.add_argument("--record", help="历史 ReviewRecord Excel 路径")
    p.add_argument("--after", help="修改后 SWRA Excel 路径")
    p.add_argument("--manifest", default=None, help="批量清单 JSON 路径（数组项包含 domain/before/record/after）")
    p.add_argument("--db", default=DB_PATH, help=f"SQLite 数据库路径（默认: {DB_PATH}）")
    p.add_argument("--offline-only", action="store_true", help="纯离线启发式对齐，不调用远端 LLM")
    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
    args = _build_arg_parser().parse_args(argv)

    llm_client = None
    if not args.offline_only:
        try:
            from backend.core.llm_client import LLMClient

            llm_client = LLMClient()
        except Exception as exc:
            logger.warning("初始化 LLMClient 失败，回退至离线对齐: %s", exc)

    jobs: List[Dict[str, Any]] = []
    if args.manifest:
        with open(args.manifest, "r", encoding="utf-8") as f:
            manifest_data = json.load(f)
        if not isinstance(manifest_data, list):
            raise ValueError("--manifest 文件内容必须为 JSON 数组")
        jobs = manifest_data
    else:
        if not args.domain or not args.record or not args.after:
            print("错误：单组模式必须指定 --domain、--record 与 --after（或使用 --manifest）", file=sys.stderr)
            return 2
        jobs = [
            {
                "domain": args.domain,
                "before": args.before,
                "record": args.record,
                "after": args.after,
            }
        ]

    total_inserted = 0
    for j in jobs:
        res = align_triplet_to_db(
            domain_id=j["domain"],
            before_path=j.get("before"),
            record_path=j["record"],
            after_path=j["after"],
            db_path=args.db,
            offline_only=args.offline_only,
            llm_client=llm_client,
        )
        total_inserted += res["inserted"]
        logger.info(
            "对齐完成 domain=%s mode=%s inserted=%d",
            j["domain"],
            res["mode"],
            res["inserted"],
        )

    print(json.dumps({"total_inserted": total_inserted, "db_path": os.path.abspath(args.db)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
