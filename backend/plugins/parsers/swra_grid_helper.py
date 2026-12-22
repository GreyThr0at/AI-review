#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWRA 底层 openpyxl 几何无损压缩助手：
1. 跳过非表示 Sheet 与隐藏行/列；
2. 完整保留整格及 CellRichText 内联删除线，输出 <del>...</del> 标记；
3. 方眼紙冗余排版列自动折叠（不设 15 列上限截断）；
4. 基于「连续空行 + 单元格边框连通域 + 着色/加粗标题行」三特征切分子区块；
5. 直接解析 xlsx 压缩包内 xl/drawings/drawing*.xml 提取悬浮文本框/流程图文字与锚定坐标。
"""

import html
import logging
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

from openpyxl.cell.rich_text import CellRichText
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

logger = logging.getLogger(__name__)


@dataclass
class MergedSpan:
    min_row: int
    max_row: int
    min_col: int
    max_col: int


@dataclass
class FloatingShape:
    row: int
    col: int
    col_letter: str
    text: str


@dataclass
class VisualBlock:
    row_start: int
    row_end: int
    is_bordered: bool
    rows: List[int]
    header_rows: List[int] = field(default_factory=list)


def _escape_html_text(text: str) -> str:
    escaped = html.escape(text, quote=False)
    return escaped.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")


def extract_cell_html_text(cell) -> str:
    """提取单元格文本并保留整格或富文本内联删除线 <del>...</del>。"""
    val = cell.value
    if val is None:
        return ""

    if isinstance(val, CellRichText):
        parts: List[str] = []
        for item in val:
            if isinstance(item, str):
                parts.append(_escape_html_text(item))
            else:
                txt = getattr(item, "text", "") or ""
                if not txt:
                    continue
                font = getattr(item, "font", None)
                is_strike = bool(getattr(font, "strike", False)) if font is not None else False
                esc = _escape_html_text(txt)
                parts.append(f"<del>{esc}</del>" if is_strike else esc)
        return "".join(parts).strip()

    raw_str = str(val).strip()
    if not raw_str:
        return ""
    esc = _escape_html_text(raw_str)
    font = getattr(cell, "font", None)
    if font is not None and bool(getattr(font, "strike", False)):
        return f"<del>{esc}</del>"
    return esc


def has_cell_border(cell) -> bool:
    """判断单元格是否存在任一方向的实线/虚线边框。"""
    border = getattr(cell, "border", None)
    if border is None:
        return False
    for side_name in ("top", "bottom", "left", "right"):
        side = getattr(border, side_name, None)
        if side is not None and getattr(side, "style", None):
            return True
    return False


def has_header_style(cell) -> bool:
    """判断单元格是否具有典型表头样式（非纯白背景填充或加粗字体）。"""
    fill = getattr(cell, "fill", None)
    if fill is not None and getattr(fill, "fill_type", None) == "solid":
        fg = getattr(fill, "fgColor", None)
        if fg is not None:
            fg_type = getattr(fg, "type", None)
            if fg_type == "theme":
                theme = getattr(fg, "theme", None)
                tint = float(getattr(fg, "tint", 0.0) or 0.0)
                # theme=0 为 Excel 默认背景白 (Background 1)，仅当施加负向灰度加深 (tint <= -0.05) 时才视为表头底纹
                if theme is not None and (int(theme) != 0 or tint <= -0.05):
                    return True
            elif fg_type == "indexed":
                idx = getattr(fg, "indexed", None)
                if idx is not None and int(idx) not in (9, 64, 65):
                    return True
            elif fg_type == "rgb" or fg_type is None:
                raw_rgb = getattr(fg, "rgb", None)
                if isinstance(raw_rgb, str):
                    rgb = raw_rgb.strip().upper()
                    if len(rgb) in (6, 8) and all(ch in "0123456789ABCDEF" for ch in rgb):
                        if rgb not in ("000000", "FFFFFF", "00000000", "FFFFFFFF", "00FFFFFF"):
                            return True
    font = getattr(cell, "font", None)
    if font is not None and bool(getattr(font, "bold", False)):
        return True
    return False


def get_hidden_rows_and_cols(ws: Worksheet) -> Tuple[Set[int], Set[int]]:
    """收集工作表中被隐藏的行号与列号集合（1-based）。"""
    hidden_rows: Set[int] = set()
    for r_idx, dim in ws.row_dimensions.items():
        if getattr(dim, "hidden", False):
            hidden_rows.add(int(r_idx))

    hidden_cols: Set[int] = set()
    for col_key, dim in ws.column_dimensions.items():
        if getattr(dim, "hidden", False):
            min_c = getattr(dim, "min", None)
            max_c = getattr(dim, "max", None)
            if min_c and max_c:
                for c in range(int(min_c), int(max_c) + 1):
                    hidden_cols.add(c)
    return hidden_rows, hidden_cols


def build_merged_cell_maps(
    ws: Worksheet,
) -> Tuple[Dict[Tuple[int, int], MergedSpan], Dict[Tuple[int, int], MergedSpan]]:
    """
    构建合并单元格索引：
    - master_map[(min_row, min_col)] -> MergedSpan
    - covered_map[(r, c)] -> MergedSpan（包含主单元格及全部被合并的子单元格）
    """
    master_map: Dict[Tuple[int, int], MergedSpan] = {}
    covered_map: Dict[Tuple[int, int], MergedSpan] = {}
    for mr in ws.merged_cells.ranges:
        span = MergedSpan(
            min_row=mr.min_row,
            max_row=mr.max_row,
            min_col=mr.min_col,
            max_col=mr.max_col,
        )
        master_map[(mr.min_row, mr.min_col)] = span
        for r in range(mr.min_row, mr.max_row + 1):
            for c in range(mr.min_col, mr.max_col + 1):
                covered_map[(r, c)] = span
    return master_map, covered_map


def segment_sheet_blocks(
    ws: Worksheet,
    hidden_rows: Set[int],
    hidden_cols: Set[int],
    master_map: Dict[Tuple[int, int], MergedSpan],
    covered_map: Dict[Tuple[int, int], MergedSpan],
) -> List[VisualBlock]:
    """
    三特征子区块切分：
    1. 连续 >= 2 行全空时断开当前区块；
    2. 具备边框连通域的行归入 bordered 表格块，与无边框自由文本块切开；
    3. 每个 bordered 表格块自动识别顶部 1~4 行着色/加粗/纵向合并表头作为 header_rows。
    """
    max_r = ws.max_row or 0
    max_c = ws.max_column or 0
    if max_r == 0 or max_c == 0:
        return []

    blocks: List[VisualBlock] = []
    cur_rows: List[int] = []
    cur_bordered: Optional[bool] = None
    blank_streak = 0

    def _flush() -> None:
        nonlocal cur_rows, cur_bordered
        if cur_rows:
            blk = VisualBlock(
                row_start=cur_rows[0],
                row_end=cur_rows[-1],
                is_bordered=bool(cur_bordered),
                rows=list(cur_rows),
            )
            if blk.is_bordered:
                blk.header_rows = _detect_header_rows(ws, blk, hidden_cols, covered_map)
            blocks.append(blk)
        cur_rows = []
        cur_bordered = None

    for r in range(1, max_r + 1):
        if r in hidden_rows:
            continue

        row_has_text = False
        row_bordered_cells = 0
        row_nonempty_cells = 0

        for c in range(1, max_c + 1):
            if c in hidden_cols:
                continue
            cell = ws.cell(row=r, column=c)
            if has_cell_border(cell):
                row_bordered_cells += 1
            span = covered_map.get((r, c))
            if span is not None and (r, c) != (span.min_row, span.min_col):
                # 合并区域内非左上格：若该合并格本身跨行延续，不视为全空行
                master_cell = ws.cell(row=span.min_row, column=span.min_col)
                if master_cell.value is not None and str(master_cell.value).strip():
                    row_has_text = True
                continue
            if cell.value is not None and str(cell.value).strip():
                row_has_text = True
                row_nonempty_cells += 1

        if not row_has_text and row_bordered_cells == 0:
            blank_streak += 1
            if blank_streak >= 2:
                _flush()
            continue

        # 单空行处理：仅在无文本且无边框时跳过，不强制切断带边框表
        if not row_has_text and row_bordered_cells > 0:
            # 边框空行直接计入边框块以防撕裂空表格行，但不计文本
            row_is_bordered = True
        else:
            row_is_bordered = row_bordered_cells >= 2 or (row_bordered_cells >= 1 and row_nonempty_cells >= 1)

        # 若前一行是单空行且当前切换了边框形态，则断开
        if blank_streak == 1 and cur_bordered is not None and cur_bordered != row_is_bordered:
            _flush()
        blank_streak = 0

        if cur_bordered is None:
            cur_bordered = row_is_bordered
            cur_rows.append(r)
        elif cur_bordered == row_is_bordered:
            cur_rows.append(r)
        else:
            _flush()
            cur_bordered = row_is_bordered
            cur_rows.append(r)

    _flush()
    return blocks


def _detect_header_rows(
    ws: Worksheet,
    block: VisualBlock,
    hidden_cols: Set[int],
    covered_map: Dict[Tuple[int, int], MergedSpan],
) -> List[int]:
    """在 bordered 区块顶部探测连续 1~4 行表头（基于背景填色/加粗及纵向合并跨度，至少保留末尾 1 行数据行）。"""
    if len(block.rows) < 2:
        return []
    max_c = ws.max_column or 0
    max_hdr_cap = min(4, len(block.rows) - 1)
    candidate_rows = block.rows[:max_hdr_cap]
    styled_rows: List[int] = []
    max_header_span_row = 0

    for idx, r in enumerate(candidate_rows):
        non_empty = 0
        styled = 0
        for c in range(1, max_c + 1):
            if c in hidden_cols:
                continue
            cell = ws.cell(row=r, column=c)
            if cell.value is not None and str(cell.value).strip():
                non_empty += 1
                if has_header_style(cell):
                    styled += 1
                span = covered_map.get((r, c))
                if idx == 0 and span is not None and span.max_row <= block.rows[max_hdr_cap - 1]:
                    max_header_span_row = max(max_header_span_row, span.max_row)
        if non_empty > 0 and (styled / non_empty) >= 0.4:
            styled_rows.append(r)
        elif styled_rows and r <= max_header_span_row:
            styled_rows.append(r)
        else:
            break

    if styled_rows:
        return styled_rows
    # 若无明显着色，但第一行存在横向多级表头合并且块行数 >= 3，默认将首行作为表头
    if len(block.rows) >= 3:
        first_r = block.rows[0]
        if max_header_span_row > first_r:
            return [r for r in candidate_rows if r <= max_header_span_row]
        return [first_r]
    return []


def compute_active_columns(
    ws: Worksheet,
    rows: List[int],
    hidden_cols: Set[int],
    covered_map: Dict[Tuple[int, int], MergedSpan],
) -> List[int]:
    """
    方眼紙冗余列自动折叠：
    保留在当前区块内至少出现过一次有效文本单元格（含跨行延续合并格的首个可见物理列）的列号（不设 15 列上限）。
    """
    max_c = ws.max_column or 0
    active: Set[int] = set()
    seen_spans: Set[Tuple[int, int, int, int]] = set()
    for r in rows:
        for c in range(1, max_c + 1):
            if c in hidden_cols:
                continue
            span = covered_map.get((r, c))
            if span is not None:
                s_key = (span.min_row, span.max_row, span.min_col, span.max_col)
                if s_key in seen_spans:
                    continue
                seen_spans.add(s_key)
                val = ws.cell(row=span.min_row, column=span.min_col).value
                if val is not None and str(val).strip():
                    first_visible_col = next(
                        (cc for cc in range(span.min_col, span.max_col + 1) if cc not in hidden_cols),
                        None,
                    )
                    if first_visible_col is not None:
                        active.add(first_visible_col)
            else:
                val = ws.cell(row=r, column=c).value
                if val is not None and str(val).strip():
                    active.add(c)
    return sorted(active)


def render_block_rows_to_html(
    ws: Worksheet,
    rows: List[int],
    active_cols: List[int],
    header_row_set: Set[int],
    master_map: Dict[Tuple[int, int], MergedSpan],
    covered_map: Dict[Tuple[int, int], MergedSpan],
) -> List[Tuple[int, str]]:
    """
    将区块指定行渲染为带精确 Excel 坐标的极简 HTML 行列表: [(excel_row, '<tr r="...">...</tr>'), ...]。
    自动将物理 colspan/rowspan 折算为折叠后的逻辑跨度；即使合并单元格为空或 min_col 不在 active_cols 中，
    也严格在其覆盖的首个逻辑交点输出占位 <td/th>，彻底杜绝右侧列左移错位。
    """
    if not active_cols or not rows:
        return []

    # 预先挑选非全空的有效渲染行，使逻辑 rowspan 与最终输出的 <tr> 数量严格一致
    valid_rows: List[int] = []
    for r in rows:
        row_has_content = False
        for c in active_cols:
            span = covered_map.get((r, c))
            mr = span.min_row if span is not None else r
            mc = span.min_col if span is not None else c
            if extract_cell_html_text(ws.cell(row=mr, column=mc)):
                row_has_content = True
                break
        if row_has_content:
            valid_rows.append(r)

    if not valid_rows:
        return []

    rendered: List[Tuple[int, str]] = []
    for r_idx, r in enumerate(valid_rows):
        tag = "th" if r in header_row_set else "td"
        cells_html: List[str] = []
        col_idx = 0
        while col_idx < len(active_cols):
            c = active_cols[col_idx]
            span = covered_map.get((r, c))
            if span is not None:
                span_active_cols = [ac for ac in active_cols if span.min_col <= ac <= span.max_col]
                logical_colspan = max(1, len(span_active_cols))
                first_active_row = next(
                    (rr for rr in valid_rows if span.min_row <= rr <= span.max_row),
                    r,
                )
                first_active_col = span_active_cols[0] if span_active_cols else c

                if r != first_active_row or c != first_active_col:
                    # 已被上方行的 rowspan 覆盖，直接跳过该合并区在此行覆盖的全部 active_cols
                    col_idx += logical_colspan
                    continue

                text = extract_cell_html_text(ws.cell(row=span.min_row, column=span.min_col))
                logical_rowspan = sum(
                    1 for rr in valid_rows[r_idx:] if span.min_row <= rr <= span.max_row
                )
                coord = f"{get_column_letter(span.min_col)}{span.min_row}"
                attrs = [f'c="{coord}"']
                if logical_rowspan > 1:
                    attrs.append(f'rowspan="{logical_rowspan}"')
                if logical_colspan > 1:
                    attrs.append(f'colspan="{logical_colspan}"')
                cells_html.append(f"<{tag} {' '.join(attrs)}>{text}</{tag}>")
                col_idx += logical_colspan
            else:
                text = extract_cell_html_text(ws.cell(row=r, column=c))
                coord = f"{get_column_letter(c)}{r}"
                cells_html.append(f'<{tag} c="{coord}">{text}</{tag}>')
                col_idx += 1

        if cells_html:
            rendered.append((r, f'<tr r="{r}">{"".join(cells_html)}</tr>'))
    return rendered


def _resolve_opc_target(base_dir: str, target: str, zip_names: Set[str]) -> str:
    """兼容 Excel 相对 OPC 路径（../drawings/drawing1.xml）与 openpyxl 根相对路径（/xl/drawings/drawing1.xml）。"""
    t = (target or "").strip().replace("\\", "/")
    if not t:
        return ""
    if t.startswith("/"):
        cand = posixpath.normpath(t.lstrip("/"))
        if cand in zip_names:
            return cand
    joined = posixpath.normpath(posixpath.join(base_dir, t.lstrip("/")))
    if joined in zip_names:
        return joined
    direct = posixpath.normpath(t.lstrip("/"))
    if direct in zip_names:
        return direct
    return joined


def extract_drawings_by_sheet(file_path: str) -> Dict[str, List[FloatingShape]]:
    """
    直接读取 xlsx/xlsm 压缩包内 XML，提取每个工作表中的悬浮文本框/AutoShape 文字与锚定坐标。
    不依赖 openpyxl 对图形的有限支持。
    """
    result: Dict[str, List[FloatingShape]] = {}
    try:
        with zipfile.ZipFile(file_path, "r") as zf:
            names = set(zf.namelist())
            if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
                return result

            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            wb_rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

            ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            ns_r_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            rel_map: Dict[str, str] = {}
            for rel in wb_rels_root:
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target")
                if rid and target:
                    rel_map[rid] = _resolve_opc_target("xl", target, names)

            for sheet_el in wb_root.findall(".//m:sheets/m:sheet", ns_main):
                title = sheet_el.attrib.get("name", "")
                rid = sheet_el.attrib.get(ns_r_attr, "")
                sheet_path = rel_map.get(rid, "")
                if not title or not sheet_path:
                    continue
                sheet_dir = posixpath.dirname(sheet_path)
                sheet_base = posixpath.basename(sheet_path)
                rels_path = posixpath.join(sheet_dir, "_rels", f"{sheet_base}.rels")
                if rels_path not in names:
                    continue

                s_rels_root = ET.fromstring(zf.read(rels_path))
                shapes: List[FloatingShape] = []
                for s_rel in s_rels_root:
                    rel_type = s_rel.attrib.get("Type", "")
                    if "drawing" not in rel_type:
                        continue
                    d_target = s_rel.attrib.get("Target", "")
                    d_path = _resolve_opc_target(sheet_dir, d_target, names)
                    if d_path not in names:
                        continue
                    shapes.extend(_parse_drawing_xml(zf.read(d_path)))

                if shapes:
                    shapes.sort(key=lambda s: (s.row, s.col))
                    result[title] = shapes
    except Exception as exc:
        logger.warning("提取悬浮图形 XML 失败 (%s): %s", file_path, exc)
    return result


def _parse_drawing_xml(xml_bytes: bytes) -> List[FloatingShape]:
    shapes: List[FloatingShape] = []
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return shapes

    ns = {
        "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    for anchor_tag in ("xdr:twoCellAnchor", "xdr:oneCellAnchor", "xdr:absoluteAnchor"):
        for anchor in root.findall(anchor_tag, ns):
            from_el = anchor.find("xdr:from", ns)
            col_idx = 1
            row_idx = 1
            if from_el is not None:
                c_el = from_el.find("xdr:col", ns)
                r_el = from_el.find("xdr:row", ns)
                if c_el is not None and c_el.text and c_el.text.isdigit():
                    col_idx = int(c_el.text) + 1
                if r_el is not None and r_el.text and r_el.text.isdigit():
                    row_idx = int(r_el.text) + 1

            paras: List[str] = []
            for p_el in anchor.findall(".//a:p", ns):
                runs = [t.text for t in p_el.findall(".//a:t", ns) if t.text]
                line = "".join(runs).strip()
                if line:
                    paras.append(line)
            full_text = " / ".join(paras).strip()
            if full_text:
                shapes.append(
                    FloatingShape(
                        row=row_idx,
                        col=col_idx,
                        col_letter=get_column_letter(col_idx),
                        text=full_text,
                    )
                )
    return shapes
