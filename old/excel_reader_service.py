#Excel/CSV 读取服务：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel读取服务：使用pandas读取Excel/CSV文件内容
支持两种文件类型：
1. 文档式布局（设计书/仕様書等）：合并单元格、自由布局、表头不在第一行
2. 数据表格式：标准行列结构，有明确的列名

分片策略：
- 每个sheet独立生成文本内容
- 如果单个sheet文本超过CHUNK_MAX_LENGTH，按行分割成多个chunk
- 不再省略任何内容，所有数据都会被review

参考minimax-xlsx skill的xlsx_reader.py实现
"""

import os
import json
import logging
import subprocess
import sys
from typing import Dict, Tuple, List
from dataclasses import dataclass, field

import pandas as pd

from config import CHUNK_MAX_LENGTH

logger = logging.getLogger(__name__)

# minimax-xlsx skill脚本目录
SKILL_DIR = os.path.join(
    os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),
    "minimax-xlsx",
    "skills-MiniMax-AI.minimax-xlsx-master-caee131900a340cb5c190b27ba83ffaa8221b256"
)

# ================= 常量配置 =================
# 文档式布局判定阈值：Unnamed列占比超过此值则认为是文档式
UNNAMED_THRESHOLD = 0.5
# 文档式布局判定阈值：整体空值率超过此值则认为是文档式
NULL_THRESHOLD = 0.5


@dataclass
class ExcelChunk:
    """Excel内容分片，每个chunk是一个独立的review单元"""
    chunk_id: str       # 唯一标识，如 "file.xlsx_Sheet1" 或 "file.xlsx_Sheet1_p1"
    label: str          # 显示标签，如 "file.xlsx - Sheet1" 或 "file.xlsx - Sheet1 (1/3)"
    text_content: str   # 该chunk的文本内容
    source_file: str    # 原始文件名
    sheet_name: str     # sheet名
    part_index: int = 0 # 分片序号（0=完整sheet, 1=第1部分, 2=第2部分...）
    total_parts: int = 1 # 总分片数
    structured_data: Dict = field(default_factory=dict)
    # ===== SWIレビュー用拡張 =====
    images: List = field(default_factory=list)   # 添付画像 [(表示名, bytes), ...]（ログ画像）
    prompt_kind: str = "swra"                    # プロンプト種別（"swra"=従来帳票, "swi"=SWIテストケース）
    swi_location: str = ""                       # 指摘location正規化用プレフィックス（例: "5.テスト項目(停止機能付き) 1（行15）"）


def read_excel_chunks(file_path: str, filename: str) -> List[ExcelChunk]:
    """
    读取Excel/CSV文件内容，按sheet分片返回chunks列表
    
    每个sheet独立生成文本，如果超过CHUNK_MAX_LENGTH则按行分割。
    不再省略任何内容，所有数据都会被review。
    
    Args:
        file_path: 文件保存路径
        filename: 原始文件名
        
    Returns:
        ExcelChunk列表，每个chunk可以独立送入LLM review
    """
    suffix = os.path.splitext(filename)[1].lower()
    
    chunks: List[ExcelChunk] = []
    
    try:
        if suffix in (".xlsx", ".xlsm"):
            chunks = _read_excel_file_chunks(file_path, filename)
        elif suffix == ".csv":
            chunks = _read_csv_file_chunks(file_path, filename, sep=",")
        elif suffix == ".tsv":
            chunks = _read_csv_file_chunks(file_path, filename, sep="\t")
        else:
            raise ValueError(f"サポートされていないファイル形式: {suffix}")
        
    except Exception as e:
        logger.error(f"读取Excel文件失败: {str(e)}")
        # 返回一个错误chunk
        chunks = [
            ExcelChunk(
                chunk_id=f"{filename}_error",
                label=f"{filename} (読み取りエラー)",
                text_content=f"【ファイル名】: {filename}\n【読み取りエラー】: {str(e)}",
                source_file=filename,
                sheet_name="error",
                structured_data={"error": str(e)}
            )
        ]
    
    return chunks


def read_excel_content(file_path: str, filename: str) -> Tuple[str, Dict]:
    """
    读取Excel/CSV文件内容，返回合并的文本摘要和结构化数据
    （向后兼容接口，内部使用read_excel_chunks实现）
    
    Args:
        file_path: 文件保存路径
        filename: 原始文件名
        
    Returns:
        (text_content, structured_data) - 合并的文本内容，结构化数据
    """
    chunks = read_excel_chunks(file_path, filename)
    
    # 合合所有chunk的文本
    all_text_parts = [c.text_content for c in chunks]
    text_content = "\n".join(all_text_parts)
    
    # 合合所有chunk的结构化数据
    structured_data = {}
    for c in chunks:
        if c.sheet_name != "error":
            structured_data[c.sheet_name] = c.structured_data
    
    return text_content, structured_data


def _get_visible_sheet_names(file_path: str):
    """
    指定したExcelファイルの表示シート名のセットを取得する
    非表示シート（hidden / veryHidden）は除外する

    Args:
        file_path: Excelファイルパス

    Returns:
        表示シート名のセット。
        openpyxlで取得できなかった場合はNone（呼び出し元は全シートを処理するフォールバック）
    """
    try:
        from openpyxl import load_workbook
        wb = load_workbook(file_path, read_only=True)
        visible_sheets = {
            ws.title for ws in wb.worksheets
            if ws.sheet_state == 'visible'
        }
        hidden_sheets = {
            ws.title for ws in wb.worksheets
            if ws.sheet_state != 'visible'
        }
        wb.close()
        if hidden_sheets:
            logger.info(f"非表示シートをスキップします: {hidden_sheets}")
        logger.info(f"表示シート: {visible_sheets}")
        return visible_sheets
    except Exception as e:
        logger.warning(f"openpyxlでシートの表示状態を取得できませんでした: {str(e)}（全シートを処理します）")
        return None


def _read_excel_file_chunks(file_path: str, filename: str) -> List[ExcelChunk]:
    """
    读取Excel(.xlsx/.xlsm)文件，按sheet分片返回chunks
    自动检测文件是文档式布局还是数据表格式
    非表示シート（hidden / veryHidden）はスキップしてレビュー対象外とする
    """
    # Step 1: 非表示シートを取得（openpyxlで判定）
    visible_sheets = _get_visible_sheet_names(file_path)

    # Step 2: 用header=None读取原始数据，检测文件类型
    raw_sheets = pd.read_excel(file_path, sheet_name=None, header=None)

    # Step 3: 用header=0读取，用于检测Unnamed列比例
    header_sheets = pd.read_excel(file_path, sheet_name=None, header=0)

    # Step 4: 对每个sheet检测类型并格式化，然后分片
    chunks: List[ExcelChunk] = []

    for sheet_name in raw_sheets.keys():
        # 非表示シートはスキップ（openpyxlで取得できた場合のみ）
        if visible_sheets is not None and sheet_name not in visible_sheets:
            logger.info(f"Sheet '{sheet_name}' は非表示シートのためレビュー対象外です")
            continue

        raw_df = raw_sheets[sheet_name]
        header_df = header_sheets[sheet_name]
        
        # 检测是否是文档式布局
        is_doc_style = _detect_doc_style(header_df)
        
        if is_doc_style:
            logger.info(f"Sheet '{sheet_name}' 检测为文档式布局，使用header=None模式读取")
            # 文档式：生成完整文本（不限行数），然后分片
            sheet_text, sheet_data = _format_doc_style_sheet_full(sheet_name, raw_df)
        else:
            logger.info(f"Sheet '{sheet_name}' 检测为数据表格式，使用header=0模式读取")
            # 表格式：生成完整文本（不限行数），然后分片
            sheet_text, sheet_data = _format_table_style_sheet_full(sheet_name, header_df)
        
        # 分片：如果sheet文本超过CHUNK_MAX_LENGTH，按行分割
        sheet_chunks = _split_sheet_to_chunks(
            sheet_text, sheet_data, filename, sheet_name, is_doc_style, raw_df, header_df
        )
        chunks.extend(sheet_chunks)
    
    return chunks


def _read_csv_file_chunks(file_path: str, filename: str, sep: str) -> List[ExcelChunk]:
    """
    读取CSV/TSV文件，按内容分片返回chunks
    """
    encodings = ["utf-8-sig", "gbk", "utf-8", "latin-1", "shift_jis"]
    df = None
    used_encoding = None
    
    for enc in encodings:
        try:
            df = pd.read_csv(file_path, sep=sep, encoding=enc)
            used_encoding = enc
            break
        except UnicodeDecodeError:
            continue
    
    if df is None:
        raise ValueError(f"CSVファイルのエンコーディングを判定できませんでした")
    
    logger.info(f"CSV文件 {filename} 使用编码: {used_encoding}")
    
    # CSV通常是数据表格式
    sheet_name = os.path.splitext(filename)[0]
    header_line = f"【ファイル名】: {filename}\n【エンコーディング】: {used_encoding}"
    
    sheet_text, sheet_data = _format_table_style_sheet_full(sheet_name, df)
    full_text = header_line + "\n" + sheet_text
    
    # 分片
    if len(full_text) <= CHUNK_MAX_LENGTH:
        return [
            ExcelChunk(
                chunk_id=f"{filename}_{sheet_name}",
                label=f"{filename} - {sheet_name}",
                text_content=full_text,
                source_file=filename,
                sheet_name=sheet_name,
                structured_data=sheet_data
            )
        ]
    else:
        # CSV过长，需要分片
        # header_line作为每个chunk的前缀
        chunks = _split_long_text_to_chunks(full_text, filename, sheet_name, sheet_data, header_prefix=header_line)
        return chunks


def _split_sheet_to_chunks(
    sheet_text: str, 
    sheet_data: Dict, 
    filename: str, 
    sheet_name: str,
    is_doc_style: bool,
    raw_df: pd.DataFrame,
    header_df: pd.DataFrame
) -> List[ExcelChunk]:
    """
    将sheet文本分片为chunks
    
    如果sheet文本 ≤ CHUNK_MAX_LENGTH：返回单个chunk
    如果sheet文本 > CHUNK_MAX_LENGTH：按行分割为多个chunk
    """
    # 文件名前缀
    file_header = f"【ファイル名】: {filename}"
    
    # 计算完整文本长度（含文件名前缀）
    full_text = file_header + "\n" + sheet_text
    
    if len(full_text) <= CHUNK_MAX_LENGTH:
        # 不需要分片，返回单个chunk
        return [
            ExcelChunk(
                chunk_id=f"{filename}_{sheet_name}",
                label=f"{filename} - {sheet_name}",
                text_content=full_text,
                source_file=filename,
                sheet_name=sheet_name,
                structured_data=sheet_data
            )
        ]
    
    # 需要分片：按行分割sheet内容
    logger.info(f"Sheet '{sheet_name}' 文本过长({len(full_text)}字符)，需要分片（每片≤{CHUNK_MAX_LENGTH}字符）")
    
    # 将sheet文本按行拆分
    lines = sheet_text.split('\n')
    
    # 找到sheet header行（前几行是sheet名称、大小、类型等元信息）
    # 这些行应该在每个chunk中重复出现
    header_end_idx = 0
    for i, line in enumerate(lines):
        if line.startswith('【セル内容') or line.startswith('【データプレビュー') or line.startswith('【列名】'):
            header_end_idx = i
            break
        # 也检查空行后的内容开始
        if line.strip() == '' and i > 2:
            header_end_idx = i + 1
            break
    
    # 如果没找到明确的header结束位置，取前4行作为header
    if header_end_idx == 0:
        header_end_idx = min(4, len(lines))
    
    sheet_header_lines = lines[:header_end_idx]
    content_lines = lines[header_end_idx:]
    
    # 估算每个chunk能容纳的内容行数
    # file_header + sheet_header + content_lines 的总长度 ≤ CHUNK_MAX_LENGTH
    fixed_overhead = len(file_header) + 1 + len('\n'.join(sheet_header_lines)) + 1
    # 每个chunk还需要加分片信息行（约100字符）
    chunk_info_overhead = 150
    available_per_chunk = CHUNK_MAX_LENGTH - fixed_overhead - chunk_info_overhead
    
    if available_per_chunk <= 0:
        # header本身就太长了，把整个sheet作为一个chunk（虽然超长）
        logger.warning(f"Sheet '{sheet_name}' header过长，无法有效分片，作为单个chunk处理")
        return [
            ExcelChunk(
                chunk_id=f"{filename}_{sheet_name}",
                label=f"{filename} - {sheet_name}",
                text_content=full_text,
                source_file=filename,
                sheet_name=sheet_name,
                structured_data=sheet_data
            )
        ]
    
    # 按行累积，当累积长度超过available_per_chunk时创建新chunk
    chunk_content_groups: List[List[str]] = []
    current_group: List[str] = []
    current_length = 0
    
    for line in content_lines:
        line_len = len(line) + 1  # +1 for newline
        
        if current_length + line_len > available_per_chunk and current_group:
            # 当前group已满，开始新group
            chunk_content_groups.append(current_group)
            current_group = [line]
            current_length = line_len
        else:
            current_group.append(line)
            current_length += line_len
    
    # 最后一个group
    if current_group:
        chunk_content_groups.append(current_group)
    
    total_parts = len(chunk_content_groups)
    logger.info(f"Sheet '{sheet_name}' 分为 {total_parts} 个chunk")
    
    # 生成chunks
    chunks: List[ExcelChunk] = []
    for part_idx, content_group in enumerate(chunk_content_groups):
        part_num = part_idx + 1
        chunk_info = f"\n【分片情報】: このシートは内容が長いため{total_parts}分割されています。これは第{part_num}/{total_parts}部分です。"
        
        chunk_text = file_header + "\n" + "\n".join(sheet_header_lines) + chunk_info + "\n" + "\n".join(content_group)
        
        chunk_id = f"{filename}_{sheet_name}_p{part_num}"
        label = f"{filename} - {sheet_name} ({part_num}/{total_parts})"
        
        chunks.append(
            ExcelChunk(
                chunk_id=chunk_id,
                label=label,
                text_content=chunk_text,
                source_file=filename,
                sheet_name=sheet_name,
                part_index=part_num,
                total_parts=total_parts,
                structured_data=sheet_data
            )
        )
    
    return chunks


def _split_long_text_to_chunks(
    full_text: str,
    filename: str,
    sheet_name: str,
    sheet_data: Dict,
    header_prefix: str = ""
) -> List[ExcelChunk]:
    """
    将过长文本按行分割为多个chunks（用于CSV等无sheet结构的文件）
    """
    lines = full_text.split('\n')
    
    # 每个chunk需要包含header_prefix
    header_len = len(header_prefix) + 1 if header_prefix else 0
    chunk_info_overhead = 150
    available_per_chunk = CHUNK_MAX_LENGTH - header_len - chunk_info_overhead
    
    if available_per_chunk <= 0:
        available_per_chunk = CHUNK_MAX_LENGTH
    
    chunk_groups: List[List[str]] = []
    current_group: List[str] = []
    current_length = 0
    
    for line in lines:
        line_len = len(line) + 1
        
        if current_length + line_len > available_per_chunk and current_group:
            chunk_groups.append(current_group)
            current_group = [line]
            current_length = line_len
        else:
            current_group.append(line)
            current_length += line_len
    
    if current_group:
        chunk_groups.append(current_group)
    
    total_parts = len(chunk_groups)
    
    chunks: List[ExcelChunk] = []
    for part_idx, group in enumerate(chunk_groups):
        part_num = part_idx + 1
        chunk_info = f"\n【分片情報】: このファイルは内容が長いため{total_parts}分割されています。これは第{part_num}/{total_parts}部分です。"
        
        if header_prefix:
            chunk_text = header_prefix + "\n" + chunk_info + "\n" + "\n".join(group)
        else:
            chunk_text = chunk_info + "\n" + "\n".join(group)
        
        chunk_id = f"{filename}_{sheet_name}_p{part_num}"
        label = f"{filename} - {sheet_name} ({part_num}/{total_parts})"
        
        chunks.append(
            ExcelChunk(
                chunk_id=chunk_id,
                label=label,
                text_content=chunk_text,
                source_file=filename,
                sheet_name=sheet_name,
                part_index=part_num,
                total_parts=total_parts,
                structured_data=sheet_data
            )
        )
    
    return chunks


# ================= Sheet格式化函数（完整版，不限行数） =================

def _format_doc_style_sheet_full(sheet_name: str, raw_df: pd.DataFrame) -> Tuple[str, Dict]:
    """
    格式化文档式布局的sheet（完整版，不限行数）
    
    策略：逐行提取非空单元格，保留位置信息
    输出格式：
      Row 1: [A] タイトル, [C] 説明文...
      Row 2: [B] 項目名, [D] 値...
    """
    lines = []
    lines.append(f"\n{'='*60}")
    lines.append(f"【シート名】: {sheet_name}")
    lines.append(f"【サイズ】: {raw_df.shape[0]}行 × {raw_df.shape[1]}列")
    lines.append(f"【ファイルタイプ】: ドキュメント形式（設計書/仕様書スタイル）")
    
    # 提取所有非空单元格内容（不再限制行数）
    content_rows = []
    
    for row_idx in range(raw_df.shape[0]):
        row_cells = []
        for col_idx in range(raw_df.shape[1]):
            value = raw_df.iloc[row_idx, col_idx]
            if pd.isna(value):
                continue
            col_letter = _col_idx_to_letter(col_idx)
            cell_value = str(value).strip()
            if cell_value:
                row_cells.append(f"[{col_letter}] {cell_value}")
        
        if row_cells:
            content_rows.append(f"  Row {row_idx + 1}: {', '.join(row_cells)}")
    
    if content_rows:
        lines.append(f"\n【セル内容（非空セルのみ、位置情報付き）】:")
        lines.extend(content_rows)
    else:
        lines.append(f"\n【セル内容】: すべて空セル")
    
    # 结构化数据
    sheet_data = {
        "sheet_type": "document",
        "shape": {"rows": raw_df.shape[0], "cols": raw_df.shape[1]},
        "content_rows": content_rows,
    }
    
    return "\n".join(lines), sheet_data


def _format_table_style_sheet_full(sheet_name: str, df: pd.DataFrame) -> Tuple[str, Dict]:
    """
    格式化数据表格式的sheet（完整版，不限行数）
    
    策略：标准表格展示，包含列名、统计信息、全部数据行
    """
    lines = []
    lines.append(f"\n{'='*60}")
    lines.append(f"【シート名】: {sheet_name}")
    lines.append(f"【サイズ】: {df.shape[0]}行 × {df.shape[1]}列")
    lines.append(f"【ファイルタイプ】: データテーブル形式")
    lines.append(f"【列名】: {', '.join(str(c) for c in df.columns)}")
    
    # 列类型
    lines.append(f"\n【列のデータ型】:")
    for col, dtype in df.dtypes.items():
        lines.append(f"  {col}: {dtype}")
    
    # 空值信息
    null_counts = df.isnull().sum()
    has_nulls = False
    for col, cnt in null_counts.items():
        if cnt > 0:
            has_nulls = True
            pct = round(cnt / max(len(df), 1) * 100, 1)
            lines.append(f"  {col}: {cnt}個の欠損値 ({pct}%)")
    if not has_nulls:
        lines.append(f"  欠損値なし")
    
    # 统计信息
    numeric_df = df.select_dtypes(include="number")
    if not numeric_df.empty:
        lines.append(f"\n【数値列の統計】:")
        desc = numeric_df.describe().round(4)
        for col in desc.columns[:6]:
            col_stats = desc[col]
            lines.append(f"  {col}: count={col_stats.get('count', 'N/A')}, "
                       f"mean={round(col_stats.get('mean', 0), 4)}, "
                       f"min={col_stats.get('min', 'N/A')}, "
                       f"max={col_stats.get('max', 'N/A')}")
        if len(desc.columns) > 6:
            lines.append(f"  ... 他{len(desc.columns)-6}列の統計省略")
    
    # 全部数据行（不再限制预览行数）
    lines.append(f"\n【データ（全{df.shape[0]}行）】:")
    # 如果列太多，只显示前15列
    display_df = df
    if display_df.shape[1] > 15:
        display_df = display_df.iloc[:, :15]
        lines.append(f"  （列数が多いため、先頭15列のみ表示）")
    for line in display_df.to_string(index=True).splitlines():
        lines.append(f"  {line}")
    
    # 结构化数据
    null_info = {
        col: {"count": int(cnt), "pct": round(cnt / max(len(df), 1) * 100, 1)}
        for col, cnt in null_counts.items()
        if cnt > 0
    }
    
    preview = df.head(10).to_dict(orient="records")
    preview = _sanitize_preview(preview)
    
    sheet_data = {
        "sheet_type": "table",
        "shape": {"rows": df.shape[0], "cols": df.shape[1]},
        "columns": [str(c) for c in df.columns],
        "dtypes": {str(col): str(dtype) for col, dtype in df.dtypes.items()},
        "null_columns": null_info,
        "preview": preview,
    }
    
    return "\n".join(lines), sheet_data


# ================= 辅助函数 =================

def _detect_doc_style(header_df: pd.DataFrame) -> bool:
    """
    检测DataFrame是否是文档式布局
    
    判定条件：
    1. Unnamed列占比超过阈值
    2. 整体空值率超过阈值
    3. 行数很少但列很多（典型的合并单元格布局）
    """
    if header_df.empty:
        return True
    
    total_cols = len(header_df.columns)
    if total_cols == 0:
        return True
    
    # 条件1: Unnamed列占比
    unnamed_count = sum(1 for c in header_df.columns if str(c).startswith('Unnamed'))
    unnamed_ratio = unnamed_count / total_cols
    
    # 条件2: 整体空值率
    total_cells = header_df.shape[0] * header_df.shape[1]
    if total_cells == 0:
        return True
    null_count = header_df.isnull().sum().sum()
    null_ratio = null_count / total_cells
    
    # 条件3: 行数很少但列很多
    few_rows_many_cols = header_df.shape[0] <= 10 and header_df.shape[1] >= 10
    
    is_doc = (unnamed_ratio >= UNNAMED_THRESHOLD) or (null_ratio >= NULL_THRESHOLD) or few_rows_many_cols
    
    logger.info(f"文档式检测: unnamed_ratio={unnamed_ratio:.2f}, null_ratio={null_ratio:.2f}, "
                f"few_rows_many_cols={few_rows_many_cols}, is_doc={is_doc}")
    
    return is_doc


def _col_idx_to_letter(col_idx: int) -> str:
    """
    将列索引转换为Excel列名 (0->A, 1->B, ..., 25->Z, 26->AA, ...)
    """
    result = ""
    col_num = col_idx
    while col_num >= 0:
        result = chr(col_num % 26 + 65) + result
        col_num = col_num // 26 - 1
    return result


def _sanitize_preview(preview: list) -> list:
    """清理预览数据中的NaN和特殊类型"""
    sanitized = []
    for record in preview:
        clean_record = {}
        for key, value in record.items():
            if pd.isna(value):
                clean_record[key] = None
            elif isinstance(value, (pd.Timestamp,)):
                clean_record[key] = str(value)
            else:
                clean_record[key] = value
        sanitized.append(clean_record)
    return sanitized