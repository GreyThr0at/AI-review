#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWRA 通用确定性全表跨行硬规则校验钩子 (common_base/hard_rules.py)。
在分片前直接对整本 DocumentParseResult 执行 O(N) 确定性扫描，100% 检出：
1. 同一 Sheet 内重复出现的要件 ID（如 SWR-010 / REQ-005 / SWRA-...）；
2. 非删除线有效文本中残留的 TBD / T.B.D. 未确定占位符。
"""

import re
import uuid
from collections import defaultdict
from typing import Dict, List, Tuple

from backend.contracts import DocumentParseResult, PointOutItem, ReviewStatus

# 典型嵌入式要件 ID 匹配模式（排除普通短词和纯数字序号，防止误报）
_REQ_ID_RE = re.compile(r"(?<![A-Za-z0-9])(?:SWR|SWRA|SYSRA|REQ|FUNC|SPEC)[-_][A-Za-z0-9]+(?:[-_][A-Za-z0-9]+)*(?![A-Za-z0-9])")
# 注意：Python Unicode 正则中 \b 会将日文汉字/假名视为 \w，因此必须用非 ASCII 字母数字边界确保「TBD未定」「初期値TBD」100% 检出
_TBD_RE = re.compile(r"(?<![A-Za-z0-9])T\.?B\.?D\.?(?![A-Za-z0-9])", re.IGNORECASE)
_DEL_BLOCK_RE = re.compile(r"<del>.*?</del>", re.DOTALL)
_TR_ROW_RE = re.compile(r'<tr\s+r="(\d+)">(.*?)</tr>', re.DOTALL)
_TD_CELL_RE = re.compile(r'<(?:td|th)\s+c="([^"]+)"[^>]*>(.*?)</(?:td|th)>', re.DOTALL)


def _deterministic_point_id(source_file: str, sheet: str, rule_ref: str, coord: str) -> str:
    return str(uuid.uuid5(uuid.NAMESPACE_URL, f"hard_rule:{source_file}:{sheet}:{rule_ref}:{coord}"))


def _strip_deleted_and_tags(html_fragment: str) -> str:
    no_del = _DEL_BLOCK_RE.sub("", html_fragment)
    return re.sub(r"<[^>]+>", " ", no_del).strip()


def check_hard_rules(parse_result: DocumentParseResult) -> List[PointOutItem]:
    """执行确定性硬校验，产出 pass_stage='hard_rule' 的高置信度指摘列表。"""
    points: List[PointOutItem] = []
    # (sheet_name, req_id) -> [(excel_row, coord), ...]
    seen_req_ids: Dict[Tuple[str, str], List[Tuple[int, str]]] = defaultdict(list)
    seen_tbd_coords: set = set()
    seen_empty_or_del_rows: set = set()

    for chunk in parse_result.chunks:
        sheet = chunk.sheet_name
        for tr_match in _TR_ROW_RE.finditer(chunk.text_content):
            row_num = int(tr_match.group(1))
            tr_body = tr_match.group(2)
            # 跳过纯表头行 <th>
            if "<th " in tr_body and "<td " not in tr_body:
                continue
            cell_matches = list(_TD_CELL_RE.finditer(tr_body))
            row_primary_req: Tuple[str, str, int] | None = None
            other_active_texts: List[str] = []
            other_has_del = False

            for col_pos, cm in enumerate(cell_matches):
                coord = cm.group(1)
                raw_inner = cm.group(2)
                has_del_tag = "<del>" in raw_inner
                active_text = _strip_deleted_and_tags(raw_inner)

                # 规则 HR-01：仅在前 2 逻辑列检查作为主标识的要件 ID 重复（避免正文引用同一 ID 误报）
                is_id_cell = False
                if active_text and col_pos <= 1:
                    for m in _REQ_ID_RE.finditer(active_text):
                        req_id = m.group(0)
                        # 仅当单元格主体就是该 ID 时计入主键
                        if len(active_text) <= len(req_id) + 12:
                            key = (sheet, req_id)
                            if (row_num, coord) not in seen_req_ids[key]:
                                seen_req_ids[key].append((row_num, coord))
                            if row_primary_req is None:
                                row_primary_req = (req_id, coord, col_pos)
                                is_id_cell = True

                if not is_id_cell:
                    if has_del_tag:
                        other_has_del = True
                    if active_text:
                        other_active_texts.append(active_text)

                if not active_text:
                    continue

                # 规则 HR-02：有效文本（非 <del>）中残留 TBD / T.B.D.
                if _TBD_RE.search(active_text):
                    tbd_key = (sheet, coord)
                    if tbd_key not in seen_tbd_coords:
                        seen_tbd_coords.add(tbd_key)
                        points.append(
                            PointOutItem(
                                id=_deterministic_point_id(parse_result.source_file, sheet, "HR-02", coord),
                                category="内容確認・Contents Confirmation",
                                severity="中",
                                location=f"{sheet} 行{row_num} ({coord})",
                                description=f"有効セルに未確定表記（TBD）が残存しています: 「{active_text[:80]}」",
                                suggestion="確定値または正式仕様に更新するか、確認期限・担当を明記してください。",
                                status=ReviewStatus.pending,
                                confidence=1.0,
                                vote_count=1,
                                rule_ref="common_base#HR-02",
                                source_chunk_id=chunk.chunk_id,
                                sheet_name=sheet,
                                pass_stage="hard_rule",
                            )
                        )

            # 规则 HR-03：有效要件 ID 行的必填核心规格格全空，或旧规格被 <del> 删除线划掉后未补写新规格（取消线未清理干净）
            if row_primary_req is not None and len(cell_matches) >= 2 and not other_active_texts:
                req_id, id_coord, _ = row_primary_req
                row_key = (sheet, row_num, req_id)
                if row_key not in seen_empty_or_del_rows:
                    seen_empty_or_del_rows.add(row_key)
                    if other_has_del:
                        desc = (
                            f"有効な要件ID「{req_id}」の仕様本文がすべて取消線（<del>）のみで、"
                            "置換後の有効仕様が未記載（または廃止要件の取消線処理が不完全）です。"
                        )
                        sug = "要件を廃止する場合は要件IDセルも含めて取消線/削除とし、改訂する場合は有効な仕様本文を追記してください。"
                    else:
                        desc = f"有効な要件ID「{req_id}」に対する必須コア仕様セルがすべて空欄です。"
                        sug = "当該要件の入力条件・処理内容または廃止理由を記載してください。"
                    points.append(
                        PointOutItem(
                            id=_deterministic_point_id(parse_result.source_file, sheet, "HR-03", id_coord),
                            category="要件定義の不備・Inadequate Requirement Definition",
                            severity="高",
                            location=f"{sheet} 行{row_num} ({id_coord})",
                            description=desc,
                            suggestion=sug,
                            status=ReviewStatus.pending,
                            confidence=1.0,
                            vote_count=1,
                            rule_ref="common_base#HR-03",
                            source_chunk_id=chunk.chunk_id,
                            sheet_name=sheet,
                            pass_stage="hard_rule",
                        )
                    )

    # 汇总重复要件 ID 指摘
    for (sheet, req_id), locs in seen_req_ids.items():
        if len(locs) > 1:
            locs_sorted = sorted(locs, key=lambda x: x[0])
            loc_desc = ", ".join(f"行{r}({c})" for r, c in locs_sorted)
            first_row, first_coord = locs_sorted[0]
            points.append(
                PointOutItem(
                    id=_deterministic_point_id(parse_result.source_file, sheet, f"HR-01:{req_id}", first_coord),
                    category="記述ミス・Miswriting",
                    severity="高",
                    location=f"{sheet} 行{first_row} ({first_coord})",
                    description=f"要件ID「{req_id}」が同一シート内で重複定義されています（該当箇所: {loc_desc}）。",
                    suggestion=f"トレーサビリティ不整合を防ぐため、重複している「{req_id}」を採番し直してください。",
                    status=ReviewStatus.pending,
                    confidence=1.0,
                    vote_count=1,
                    rule_ref="common_base#HR-01",
                    sheet_name=sheet,
                    pass_stage="hard_rule",
                )
            )

    return points
