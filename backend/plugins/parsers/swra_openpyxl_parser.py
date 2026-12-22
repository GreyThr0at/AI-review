#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWRA 无损解析插件 (StageParserProtocol 实现)：
- 彻底取代旧版 pandas 15 列截断与断头切分；
- 输出带精确单元格坐标 (r / c) 与删除线 (<del>) 的极简 HTML 区块；
- 超长表格分片自动冻结多级表头 (Sticky Header) 并延续左侧跨行合并父级条件；
- 自动构建全书 <=3000 字符全局实体摘要 (global_digest_text) 与长表跨行紧凑骨架 (SheetSkeleton)。
"""

import csv
import html
import logging
import os
import re
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl

from backend.contracts import (
    BlockLayoutType,
    DocumentParseResult,
    DocumentStage,
    ParsedChunk,
    SheetSkeleton,
)
from backend.exceptions import DocumentParseError
from backend.plugins.parsers.swra_grid_helper import (
    FloatingShape,
    VisualBlock,
    build_merged_cell_maps,
    compute_active_columns,
    extract_cell_html_text,
    extract_drawings_by_sheet,
    get_hidden_rows_and_cols,
    render_block_rows_to_html,
    segment_sheet_blocks,
)

logger = logging.getLogger(__name__)

GLOBAL_DIGEST_MAX_CHARS = 3000
SKELETON_MIN_DATA_ROWS = 15
SKELETON_MAX_COLS = 4
SKELETON_CELL_MAX_CHARS = 80


def _is_swi_filename(filename: str) -> bool:
    base = os.path.splitext(os.path.basename(filename or ""))[0]
    return "swi" in base.lower() or "ソフトウェア結合テスト" in base


def _classify_block_layout(
    sheet_name: str,
    block: VisualBlock,
    header_text: str,
    body_sample_text: str,
    shape_count: int,
) -> BlockLayoutType:
    """基于 Sheet 名、表头关键词与边框/图形密度判定子表版式原型。"""
    s_lower = sheet_name.lower()
    if any(kw in sheet_name or kw in s_lower for kw in ("表紙", "cover", "変更履歴", "改訂履歴", "目次", "index", "history")):
        return BlockLayoutType.revision_or_meta

    if shape_count >= 5 and (not block.is_bordered or len(block.rows) <= 6):
        return BlockLayoutType.diagram_heavy

    if not block.is_bordered:
        return BlockLayoutType.prose_specification

    combined = f"{sheet_name} {header_text} {body_sample_text[:300]}"
    if any(kw in combined for kw in ("状態遷移", "マトリクス", "マトリックス", "真理値", "遷移先", "遷移条件", "State")):
        return BlockLayoutType.state_matrix

    if any(kw in combined for kw in ("信号名", "入出力", "I/O", "パラメータ", "初期値", "単位", "分解能", "最小値", "最大値", "RAM", "EEPROM")):
        return BlockLayoutType.io_signal_table

    return BlockLayoutType.condition_action_table


class SWRAOpenpyxlParser:
    """SWRA 阶段通用非定型账票无损解析器（遵循 StageParserProtocol）。"""

    stage: DocumentStage = DocumentStage.swra

    def can_handle(self, filename: str, file_path: str = "") -> bool:
        ext = os.path.splitext(filename or "")[1].lower()
        if ext not in (".xlsx", ".xlsm", ".csv", ".tsv"):
            return False
        return not _is_swi_filename(filename)

    def parse(
        self,
        file_path: str,
        filename: str,
        chunk_max_chars: int = 36000,
        options: Optional[Dict[str, Any]] = None,
    ) -> DocumentParseResult:
        if not os.path.exists(file_path):
            raise DocumentParseError(f"待解析文件不存在: {file_path}")

        ext = os.path.splitext(filename or file_path)[1].lower()
        if ext in (".csv", ".tsv"):
            return self._parse_delimited(file_path, filename, sep="," if ext == ".csv" else "\t", chunk_max_chars=chunk_max_chars)
        if ext in (".xlsx", ".xlsm"):
            return self._parse_workbook(file_path, filename, chunk_max_chars=chunk_max_chars)
        raise DocumentParseError(f"SWRA解析器不支持的文件格式: {ext}")

    def _parse_workbook(
        self,
        file_path: str,
        filename: str,
        chunk_max_chars: int,
    ) -> DocumentParseResult:
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True, rich_text=True)
        except Exception as exc:
            # 某些非标准工作簿 rich_text=True 可能异常，回退普通模式
            try:
                wb = openpyxl.load_workbook(file_path, data_only=True)
            except Exception as exc2:
                raise DocumentParseError(f"无法打开Excel工作簿 {filename}: {exc2}") from exc

        drawings_by_sheet = extract_drawings_by_sheet(file_path)
        chunks: List[ParsedChunk] = []
        sheet_skeletons: List[SheetSkeleton] = []
        digest_lines: List[str] = [f"【ファイル名】: {filename}"]
        visible_sheet_names: List[str] = []
        entity_tokens: List[str] = []
        seen_entities: Set[str] = set()
        sheet_rows_meta: Dict[str, List[Dict[str, Any]]] = {}

        try:
            for ws in wb.worksheets:
                if ws.sheet_state != "visible":
                    logger.info("跳过非表示 Sheet: %s", ws.title)
                    continue
                visible_sheet_names.append(ws.title)
                shapes = drawings_by_sheet.get(ws.title, [])
                hidden_rows, hidden_cols = get_hidden_rows_and_cols(ws)
                master_map, covered_map = build_merged_cell_maps(ws)
                blocks = segment_sheet_blocks(ws, hidden_rows, hidden_cols, master_map, covered_map)

                # 若整个 Sheet 几乎全是悬浮图形（无有效单元格块），生成图形专属分片
                if not blocks and shapes:
                    shape_text = self._format_shapes_block(shapes)
                    chunks.append(
                        ParsedChunk(
                            chunk_id=f"{filename}_{ws.title}_shapes",
                            label=f"{filename} - {ws.title} (図形)",
                            source_file=filename,
                            sheet_name=ws.title,
                            stage=DocumentStage.swra,
                            layout_type=BlockLayoutType.diagram_heavy,
                            text_content=f"【ファイル名】: {filename}\n【シート名】: {ws.title}\n{shape_text}",
                            excel_row_start=shapes[0].row,
                            excel_row_end=shapes[-1].row,
                            structured_data={"shape_count": len(shapes)},
                        )
                    )
                    continue

                assigned_shape_ids: Set[int] = set()
                sheet_skeleton_rows: List[str] = []
                sheet_skeleton_row_count = 0
                sheet_rows_meta[ws.title] = []

                for b_idx, block in enumerate(blocks, start=1):
                    active_cols = compute_active_columns(ws, block.rows, hidden_cols, covered_map)
                    if not active_cols:
                        continue

                    header_set = set(block.header_rows)
                    header_rendered = render_block_rows_to_html(
                        ws, block.header_rows, active_cols, header_set, master_map, covered_map
                    )
                    sticky_header_html = "\n".join(h_html for _, h_html in header_rendered)

                    data_rows = [r for r in block.rows if r not in header_set]
                    all_rendered = render_block_rows_to_html(
                        ws, block.rows, active_cols, header_set, master_map, covered_map
                    )
                    if not all_rendered:
                        continue

                    # 收集实体摘要（前 3 逻辑列的高价值标识、信号名、状态名）与硬校验行快照
                    for r in data_rows:
                        row_vals = []
                        for ac in active_cols[:3]:
                            span = covered_map.get((r, ac))
                            mr = span.min_row if span else r
                            mc = span.min_col if span else ac
                            txt = extract_cell_html_text(ws.cell(row=mr, column=mc))
                            plain = re.sub(r"<[^>]+>", " ", txt).strip()
                            if plain:
                                row_vals.append(plain)
                                if 2 <= len(plain) <= 40 and plain not in seen_entities and len(entity_tokens) < 120:
                                    seen_entities.add(plain)
                                    entity_tokens.append(f"{plain}(@{ws.title}!R{r})")
                        if row_vals:
                            sheet_rows_meta[ws.title].append(
                                {
                                    "row": r,
                                    "first_cells": row_vals,
                                    "has_del": any(
                                        "<del>" in extract_cell_html_text(ws.cell(row=r, column=ac))
                                        for ac in active_cols
                                    ),
                                }
                            )

                    # 挂载落在本区块行范围内的悬浮图形
                    block_shapes: List[FloatingShape] = []
                    for s_idx, sh in enumerate(shapes):
                        if s_idx in assigned_shape_ids:
                            continue
                        if block.row_start - 2 <= sh.row <= block.row_end + 2:
                            block_shapes.append(sh)
                            assigned_shape_ids.add(s_idx)

                    header_plain = re.sub(r"<[^>]+>", " ", sticky_header_html)
                    body_plain = re.sub(r"<[^>]+>", " ", "\n".join(x for _, x in all_rendered[:6]))
                    layout_type = _classify_block_layout(
                        ws.title, block, header_plain, body_plain, len(block_shapes)
                    )

                    # 若为长边框数据表（>=15 行），提取跨行紧凑骨架表
                    if block.is_bordered and len(data_rows) >= SKELETON_MIN_DATA_ROWS:
                        skel_cols = active_cols[:SKELETON_MAX_COLS]
                        skel_hdr = self._render_compact_skeleton_rows(
                            ws, block.header_rows, skel_cols, header_set, covered_map
                        )
                        skel_body = self._render_compact_skeleton_rows(
                            ws, data_rows, skel_cols, header_set, covered_map
                        )
                        sheet_skeleton_rows.extend(skel_hdr)
                        sheet_skeleton_rows.extend(skel_body)
                        sheet_skeleton_row_count += len(data_rows)

                    block_chunks = self._build_block_chunks(
                        ws=ws,
                        filename=filename,
                        sheet_name=ws.title,
                        block_index=b_idx,
                        block=block,
                        active_cols=active_cols,
                        header_set=header_set,
                        sticky_header_html=sticky_header_html,
                        master_map=master_map,
                        covered_map=covered_map,
                        layout_type=layout_type,
                        block_shapes=block_shapes,
                        chunk_max_chars=chunk_max_chars,
                    )
                    chunks.extend(block_chunks)

                # 将剩余未匹配行区的悬浮图形挂入该 Sheet 最后一个分片
                unassigned_shapes = [sh for idx, sh in enumerate(shapes) if idx not in assigned_shape_ids]
                if unassigned_shapes and chunks and chunks[-1].sheet_name == ws.title:
                    chunks[-1].text_content += "\n" + self._format_shapes_block(unassigned_shapes)

                if sheet_skeleton_rows:
                    sheet_skeletons.append(
                        SheetSkeleton(
                            sheet_name=ws.title,
                            row_count=sheet_skeleton_row_count,
                            skeleton_html="<table>\n" + "\n".join(sheet_skeleton_rows) + "\n</table>",
                        )
                    )
        finally:
            wb.close()

        if not visible_sheet_names:
            raise DocumentParseError(f"工作簿 {filename} 不包含任何可见工作表")

        digest_lines.append("【表示シート一覧】: " + ", ".join(visible_sheet_names))
        if entity_tokens:
            digest_lines.append("【主要項目・信号・状態インデックス】: " + " / ".join(entity_tokens))
        global_digest = "\n".join(digest_lines)
        if len(global_digest) > GLOBAL_DIGEST_MAX_CHARS:
            global_digest = global_digest[: GLOBAL_DIGEST_MAX_CHARS - 12] + "\n…（摘要省略）"

        return DocumentParseResult(
            source_file=filename,
            stage=DocumentStage.swra,
            global_digest_text=global_digest,
            chunks=chunks,
            sheet_skeletons=sheet_skeletons,
            auto_points=[],
            raw_workbook_meta={
                "visible_sheets": visible_sheet_names,
                "sheet_rows_meta": sheet_rows_meta,
            },
        )

    def _build_block_chunks(
        self,
        ws,
        filename: str,
        sheet_name: str,
        block_index: int,
        block: VisualBlock,
        active_cols: List[int],
        header_set: Set[int],
        sticky_header_html: str,
        master_map,
        covered_map,
        layout_type: BlockLayoutType,
        block_shapes: List[FloatingShape],
        chunk_max_chars: int,
    ) -> List[ParsedChunk]:
        shapes_suffix = ("\n" + self._format_shapes_block(block_shapes)) if block_shapes else ""
        meta_prefix = (
            f"【ファイル名】: {filename}\n"
            f"【シート名】: {sheet_name}\n"
            f"【ブロック】: Block-{block_index} (Excel行 {block.row_start}~{block.row_end}, 版式: {layout_type.value})\n"
        )

        # 整块尝试：未超 chunk_max_chars 时物理不断表
        full_rendered = render_block_rows_to_html(
            ws, block.rows, active_cols, header_set, master_map, covered_map
        )
        full_table = "<table>\n" + "\n".join(row_html for _, row_html in full_rendered) + "\n</table>"
        full_text = meta_prefix + full_table + shapes_suffix

        if len(full_text) <= chunk_max_chars:
            return [
                ParsedChunk(
                    chunk_id=f"{filename}_{sheet_name}_b{block_index}",
                    label=f"{filename} - {sheet_name} (Block {block_index}, R{block.row_start}-{block.row_end})",
                    source_file=filename,
                    sheet_name=sheet_name,
                    stage=DocumentStage.swra,
                    layout_type=layout_type,
                    text_content=full_text,
                    excel_row_start=block.row_start,
                    excel_row_end=block.row_end,
                    sticky_header_html=sticky_header_html,
                    part_index=0,
                    total_parts=1,
                    structured_data={"active_col_count": len(active_cols)},
                )
            ]

        # 超长表分片：保留 sticky_header_html 并通过 slice 独立渲染自动延续左侧跨行合并父级单元格
        data_rows = [r for r in block.rows if r not in header_set]
        if not data_rows:
            data_rows = list(block.rows)

        fixed_overhead = len(meta_prefix) + len(sticky_header_html) + 180
        available = max(2000, chunk_max_chars - fixed_overhead)

        # 先按单行渲染长度分批决定行号切片
        row_groups: List[List[int]] = []
        cur_group: List[int] = []
        cur_len = 0
        row_html_map = dict(full_rendered)
        for r in data_rows:
            r_len = len(row_html_map.get(r, "")) + 1
            if cur_len + r_len > available and cur_group:
                row_groups.append(cur_group)
                cur_group = [r]
                cur_len = r_len
            else:
                cur_group.append(r)
                cur_len += r_len
        if cur_group:
            row_groups.append(cur_group)

        total_parts = len(row_groups)
        # 按锚定行号就近分配悬浮图形至对应的分片（避免所有图形被统一堆到最后一片导致坐标错配）
        shapes_by_part: Dict[int, List[FloatingShape]] = {i: [] for i in range(1, total_parts + 1)}
        for sh in block_shapes:
            best_part = total_parts
            best_dist = 10**9
            for p_idx, grp in enumerate(row_groups, start=1):
                if grp[0] <= sh.row <= grp[-1]:
                    best_part = p_idx
                    best_dist = 0
                    break
                dist = min(abs(sh.row - grp[0]), abs(sh.row - grp[-1]))
                if dist < best_dist:
                    best_dist = dist
                    best_part = p_idx
            shapes_by_part[best_part].append(sh)

        result_chunks: List[ParsedChunk] = []
        for idx, r_group in enumerate(row_groups, start=1):
            # 对该切片独立调用 render_block_rows_to_html，使左侧跨行合并父单元格在首行自动显现！
            slice_rendered = render_block_rows_to_html(
                ws, r_group, active_cols, set(), master_map, covered_map
            )
            body_html = "\n".join(x for _, x in slice_rendered)
            if len(r_group) == 1 and len(body_html) > available:
                # 单行超长单元格安全截断并保持闭合标签，防止撑爆模型上下文
                body_html = body_html[: max(1000, available - 64)] + "…（単一セル長大テキスト省略）</td></tr>"
            part_note = (
                f"【分片情報】: Block-{block_index} は長大表のため {total_parts} 分割されています（第 {idx}/{total_parts} 部分, Excel行 {r_group[0]}~{r_group[-1]}）。\n"
            )
            table_parts = ["<table>"]
            if sticky_header_html:
                table_parts.append(sticky_header_html)
            table_parts.append(body_html)
            table_parts.append("</table>")
            part_text = meta_prefix + part_note + "\n".join(table_parts)
            part_shapes = shapes_by_part.get(idx, [])
            if part_shapes:
                part_text += "\n" + self._format_shapes_block(part_shapes)

            result_chunks.append(
                ParsedChunk(
                    chunk_id=f"{filename}_{sheet_name}_b{block_index}_p{idx}",
                    label=f"{filename} - {sheet_name} (Block {block_index}, {idx}/{total_parts})",
                    source_file=filename,
                    sheet_name=sheet_name,
                    stage=DocumentStage.swra,
                    layout_type=layout_type,
                    text_content=part_text,
                    excel_row_start=r_group[0],
                    excel_row_end=r_group[-1],
                    sticky_header_html=sticky_header_html,
                    part_index=idx,
                    total_parts=total_parts,
                    structured_data={"active_col_count": len(active_cols)},
                )
            )
        return result_chunks

    @staticmethod
    def _render_compact_skeleton_rows(
        ws,
        rows: List[int],
        skel_cols: List[int],
        header_set: Set[int],
        covered_map,
    ) -> List[str]:
        out: List[str] = []
        for r in rows:
            tag = "th" if r in header_set else "td"
            cells: List[str] = []
            non_empty = False
            for c in skel_cols:
                span = covered_map.get((r, c))
                mr = span.min_row if span else r
                mc = span.min_col if span else c
                txt = extract_cell_html_text(ws.cell(row=mr, column=mc))
                plain = re.sub(r"<[^>]+>", " ", txt).strip()
                if plain:
                    non_empty = True
                if len(plain) > SKELETON_CELL_MAX_CHARS:
                    plain = plain[: SKELETON_CELL_MAX_CHARS] + "…"
                cells.append(f"<{tag}>{html.escape(plain, quote=False)}</{tag}>")
            if non_empty:
                out.append(f'<tr r="{r}">{"".join(cells)}</tr>')
        return out

    @staticmethod
    def _format_shapes_block(shapes: List[FloatingShape]) -> str:
        lines = ["【フローティング図形・テキストボックス抽出】:"]
        for sh in shapes:
            lines.append(f"  - [Anchor: {sh.col_letter}{sh.row}付近] {sh.text}")
        return "\n".join(lines)

    def _parse_delimited(
        self,
        file_path: str,
        filename: str,
        sep: str,
        chunk_max_chars: int,
    ) -> DocumentParseResult:
        text_raw = None
        for enc in ("utf-8-sig", "utf-8", "cp932", "gbk", "latin-1"):
            try:
                with open(file_path, "r", encoding=enc) as fh:
                    text_raw = fh.read()
                break
            except UnicodeDecodeError:
                continue
        if text_raw is None:
            raise DocumentParseError(f"无法识别文本编码: {filename}")

        rows_list = list(csv.reader(text_raw.splitlines(), delimiter=sep))
        sheet_name = os.path.splitext(filename)[0]
        if not rows_list:
            raise DocumentParseError(f"文件内容为空: {filename}")

        header_html = (
            '<tr r="1">'
            + "".join(f"<th>{html.escape(c.strip(), quote=False)}</th>" for c in rows_list[0])
            + "</tr>"
        )
        body_lines = []
        for idx, rvals in enumerate(rows_list[1:], start=2):
            if not any(v.strip() for v in rvals):
                continue
            body_lines.append(
                (
                    idx,
                    f'<tr r="{idx}">'
                    + "".join(f"<td>{html.escape(c.strip(), quote=False)}</td>" for c in rvals)
                    + "</tr>",
                )
            )

        chunks: List[ParsedChunk] = []
        cur_lines: List[Tuple[int, str]] = []
        cur_len = len(header_html) + 120
        groups: List[List[Tuple[int, str]]] = []
        for item in body_lines:
            if cur_len + len(item[1]) > chunk_max_chars and cur_lines:
                groups.append(cur_lines)
                cur_lines = [item]
                cur_len = len(header_html) + 120 + len(item[1])
            else:
                cur_lines.append(item)
                cur_len += len(item[1])
        if cur_lines:
            groups.append(cur_lines)

        total = max(1, len(groups))
        for p_idx, grp in enumerate(groups or [[]], start=1):
            r_start = grp[0][0] if grp else 1
            r_end = grp[-1][0] if grp else 1
            content = (
                f"【ファイル名】: {filename}\n【シート名】: {sheet_name}\n"
                f"<table>\n{header_html}\n"
                + "\n".join(x for _, x in grp)
                + "\n</table>"
            )
            chunks.append(
                ParsedChunk(
                    chunk_id=f"{filename}_{sheet_name}_p{p_idx}",
                    label=f"{filename} - {sheet_name} ({p_idx}/{total})",
                    source_file=filename,
                    sheet_name=sheet_name,
                    stage=DocumentStage.swra,
                    layout_type=BlockLayoutType.condition_action_table,
                    text_content=content,
                    excel_row_start=r_start,
                    excel_row_end=r_end,
                    sticky_header_html=header_html,
                    part_index=p_idx,
                    total_parts=total,
                )
            )

        return DocumentParseResult(
            source_file=filename,
            stage=DocumentStage.swra,
            global_digest_text=f"【ファイル名】: {filename}\n【表示シート一覧】: {sheet_name}",
            chunks=chunks,
        )
