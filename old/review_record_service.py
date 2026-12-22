# 基于模板 Excel 生成 AIReviewRecord（AI 审查记录 Excel）

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AIReviewRecord Excel生成服务
review完成后，基于模板Excel生成一本AIレビュー記録Excel文档
"""

import os
import copy
import json
import math
import logging
import re
from datetime import datetime
from typing import List, Dict, Tuple, Optional

import openpyxl
from openpyxl.utils import get_column_letter

from models import PointOutItem, ReviewStatus
from config import UPLOAD_DIR, RECORD_TEMPLATE_PATH

logger = logging.getLogger(__name__)

# 模板Excel路径（从config获取）
TEMPLATE_PATH = RECORD_TEMPLATE_PATH

# テンプレートで罫線・書式が用意されている最終データ行（row6〜35 = 30件分）
TEMPLATE_LAST_DATA_ROW = 35

# テーブルの最終列（A〜Q）
TABLE_LAST_COLUMN = 17

# 原因区分映射：skill的cause_category → ManagementSet中的原因区分选项
# 这些值来自ManagementSet sheet页的定义
CAUSE_CATEGORY_MAP = {
    "内容確認・Contents Confirmation": "内容確認・Contents Confirmation",
    "要件定義の不備・Inadequate Requirement Definition": "要件定義の不備・Inadequate Requirement Definition",
    "要求自体の不備・Inadequate Requirement": "要求自体の不備・Inadequate Requirement",
    "情報 (プロジェクト)・Information (Project)": "情報 (プロジェクト)・Information (Project)",
    "記述ミス・Miswriting": "記述ミス・Miswriting",
}

# 子原因映射：原因区分 → 子原因列表
# 来自原因区分_子原因列表.txt的正式定义
SUB_CAUSE_MAP = {
    "内容確認・Contents Confirmation": [
        "外部から作成成果物の質問",
    ],
    "要件定義の不備・Inadequate Requirement Definition": [
        "ベースソース理解不足",
        "開発プラットフォーム理解不足",
        "上位関連資料理解不足",
        "背景知識理解不足",
        "機能・条件・処理の設計漏れ",
        "異常系の処理漏れ",
        "未明確内容の未確認（バグ/課題発生原因になる）",
        "PJ内情報の未伝達・誤伝達（バグ/課題発生原因になる）",
        "情報理解の不一致（バグ/課題発生原因になる）",
        "ドキュメント作成時の誤記（バグ/課題発生原因になる）",
        "作成成果物の記載不完全（バグ/課題発生原因になる）",
        "作成成果物の内容表現不適切（バグ/課題発生原因になる）",
        "既存帳票の問題（バグ/課題発生原因になる）",
        "既存帳票の問題（バグ/課題発生原因にならない）",
    ],
    "要求自体の不備・Inadequate Requirement": [
        "外部から入手資料の問題",
        "外部から情報の誤伝達・未伝達",
    ],
    "情報 (プロジェクト)・Information (Project)": [
        "未明確内容の未確認（バグ/課題発生原因になる）",
        "PJ内情報の未伝達・誤伝達（バグ/課題発生原因になる）",
        "情報理解の不一致（バグ/課題発生原因になる）",
        "未明確内容の未確認（バグ/課題発生原因にならない）",
        "PJ内情報の未伝達・誤伝達（バグ/課題発生原因にならない）",
        "情報理解の不一致（バグ/課題発生原因にならない）",
        "レビュー中仕様変更",
    ],
    "記述ミス・Miswriting": [
        "ドキュメント作成時の誤記（バグ/課題発生原因にならない）",
        "作成成果物の内容表現不適切（バグ/課題発生原因にならない）",
        "作成成果物の日本語ミス",
        "トレーサビリティ番号関連の問題",
        "チェックリスト関連の問題",
    ],
}

# 重要度映射：AI输出的severity → Excel中的表示
SEVERITY_MAP = {
    "高": "高・High",
    "中": "中・Medium",
    "低": "低・Low",
    "High": "高・High",
    "Medium": "中・Medium",
    "Low": "低・Low",
}


def generate_review_record(
    points: List[PointOutItem],
    source_filename: str,
    review_date: datetime,
    output_dir: str = UPLOAD_DIR,
    descriptions: Optional[List[str]] = None,
    filename_suffix: str = "",
) -> str:
    """
    生成AIReviewRecord Excel文件
    
    Args:
        points: AI指摘列表
        source_filename: 用户上传的原始资料文件名
        review_date: review日期
        output_dir: 输出目录
        descriptions: B列に書き込む指摘本文（指定時はpoint.descriptionの代わりに使用。
                      中国語版生成用）
        filename_suffix: 出力ファイル名に付与する接尾辞（例: "_CN"）
        
    Returns:
        生成的Excel文件路径
    """
    logger.info(f"开始生成AIReviewRecord Excel: source={source_filename}, points={len(points)}")
    
    # 1. 加载模板Excel
    if not os.path.exists(TEMPLATE_PATH):
        logger.error(f"模板文件不存在: {TEMPLATE_PATH}")
        raise FileNotFoundError(f"模板文件不存在: {TEMPLATE_PATH}")
    
    wb = openpyxl.load_workbook(TEMPLATE_PATH)

    # 1-1. 表紙Coverのバージョン欄（K3、K3:L3結合セル）にバージョン番号を設定
    for sheet_name in wb.sheetnames:
        if 'Cover' in sheet_name or '表紙' in sheet_name:
            wb[sheet_name]['K3'] = "V1.0"
            logger.info(f"表紙バージョン設定: {sheet_name}!K3 = V1.0")
            break
    
    # 2. 从ManagementSet sheet读取原因区分选项（不读取子原因，使用硬编码的正确数据）
    management_set_data = _read_management_set(wb)
    cause_options = management_set_data.get("cause_categories", [])
    # 不使用ManagementSet的子原因数据，因为硬编码的SUB_CAUSE_MAP更准确
    # sub_cause_options = management_set_data.get("sub_causes", {})
    
    if cause_options:
        logger.info(f"从ManagementSet读取到原因区分选项: {cause_options}")
    # 不覆盖SUB_CAUSE_MAP，使用原因区分_子原因列表.txt中的正确数据
    
    # 3. 提取资料名（去掉扩展名和路径）
    doc_name = _extract_doc_name(source_filename)
    
    # 4. 生成日期字符串 YYMMDD
    date_str = review_date.strftime("%y%m%d")
    date_display = f"{review_date.year}/{review_date.month}/{review_date.day}"
    
    # 5. 修改sheet名：RecordList → YYMMDDRecordList
    ws_record = None
    for sheet_name in wb.sheetnames:
        if "RecordList" in sheet_name:
            ws_record = wb[sheet_name]
            new_sheet_name = f"{date_str}RecordList"
            ws_record.title = new_sheet_name
            logger.info(f"Sheet名修改: {sheet_name} → {new_sheet_name}")
            break
    
    if ws_record is None:
        logger.error("模板中没有找到RecordList sheet")
        raise ValueError("模板中没有找到RecordList sheet")
    
    # 6. 修改A4/B4（合并格）：在"AIレビュー"前面加上资料名
    # 先读取A4当前值
    a4_value = ws_record.cell(row=4, column=1).value
    if a4_value and "AIレビュー" in str(a4_value):
        ws_record.cell(row=4, column=1).value = f"{doc_name} AIレビュー"
    else:
        # 如果A4没有AIレビュー，直接设置
        ws_record.cell(row=4, column=1).value = f"{doc_name} AIレビュー"
    logger.info(f"A4/B4 设置为: {doc_name} AIレビュー")
    
    # 7. C4 填review日期
    ws_record.cell(row=4, column=3).value = date_display
    logger.info(f"C4 设置为: {date_display}")
    
    # 8. F4/G4/H4（合并）放资料改完后的名字
    # 资料名格式：【管理L5】资料名
    modified_doc_name = f"【管理L5】{doc_name}"
    ws_record.cell(row=4, column=6).value = modified_doc_name
    logger.info(f"F4/G4/H4 设置为: {modified_doc_name}")
    
    # 9. 从第6行开始，每条指摘对应一行
    # B列: AI指摘内容, C列: 対応待ち, D列: 重要度, E列: 空, F列: 原因区分, G列: 子原因
    # テンプレートの書式は30件分（〜行35）しか無いため、超過分は最終行の書式を複製する
    for i in range(len(points)):
        row_num = 6 + i
        if row_num > TEMPLATE_LAST_DATA_ROW:
            _copy_row_style(ws_record, TEMPLATE_LAST_DATA_ROW, row_num, TABLE_LAST_COLUMN)
            # テンプレートのデータ行と同じく I:J（対策）を結合する
            ws_record.merge_cells(start_row=row_num, start_column=9,
                                  end_row=row_num, end_column=10)
            ws_record.cell(row=row_num, column=1).value = i + 1

    for i, point in enumerate(points):
        row_num = 6 + i
        
        # B列: 指摘内容（descriptions指定時は翻訳済み本文を使用）
        base_description = point.description
        if descriptions is not None and i < len(descriptions) and descriptions[i]:
            base_description = descriptions[i]
        description_text = base_description
        if point.location and point.location != "不明":
            description_text = f"[{point.location}] {base_description}"
        ws_record.cell(row=row_num, column=2).value = description_text
        # 行11等の固定行高を、文字量に応じた高さへ調整する
        _apply_row_height(ws_record, row_num, description_text)
        
        # C列: 対応待ち・Waiting
        ws_record.cell(row=row_num, column=3).value = "対応待ち・Waiting"
        
        # D列: 重要度
        severity_str = SEVERITY_MAP.get(point.severity, "中・Medium")
        ws_record.cell(row=row_num, column=4).value = severity_str
        
        # E列: 不填
        
        # F列: 原因区分（使用skill的cause_category）
        cause_category = point.category
        # 尝试匹配ManagementSet中的选项
        matched_cause = _match_cause_category(cause_category, cause_options)
        ws_record.cell(row=row_num, column=6).value = matched_cause
        
        # G列: 子原因（根据原因区分选择子原因）
        # 先用matched_cause精确查找，再用日文部分模糊查找
        sub_cause_list = SUB_CAUSE_MAP.get(matched_cause, [])
        if not sub_cause_list:
            # 尝试只用日文部分匹配
            for key in SUB_CAUSE_MAP:
                if '・' in key:
                    jp_part = key.split('・')[0]
                    if jp_part in matched_cause or matched_cause in jp_part:
                        sub_cause_list = SUB_CAUSE_MAP[key]
                        break
        if not sub_cause_list:
            # 尝试只用英文部分匹配
            for key in SUB_CAUSE_MAP:
                if '・' in key:
                    en_part = key.split('・')[1] if len(key.split('・')) > 1 else ""
                    if en_part and (en_part in matched_cause or matched_cause in en_part):
                        sub_cause_list = SUB_CAUSE_MAP[key]
                        break
        
        if sub_cause_list:
            # 根据指摘内容智能选择最相关的子原因
            sub_cause = _select_sub_cause(point.description, sub_cause_list)
            ws_record.cell(row=row_num, column=7).value = sub_cause
        else:
            # 如果仍然找不到子原因，使用默认的第一个子原因（从所有子原因中选）
            logger.warning(f"无法找到原因区分 '{matched_cause}' 的子原因列表，使用默认值")
            ws_record.cell(row=row_num, column=7).value = "ー"
        
        logger.info(f"Row {row_num}: B={description_text[:30]}..., C=対応待ち, D={severity_str}, F={matched_cause}, G={ws_record.cell(row=row_num, column=7).value}")
    
    # 10. 生成输出文件名：【管理L5】资料名_AIReviewRecord.xlsx
    output_filename = f"【管理L5】{doc_name}_AIReviewRecord{filename_suffix}.xlsx"
    output_path = os.path.join(output_dir, output_filename)
    
    # 确保输出目录存在
    os.makedirs(output_dir, exist_ok=True)
    
    # 保存Excel
    wb.save(output_path)
    wb.close()
    
    logger.info(f"AIReviewRecord Excel已生成: {output_path}")
    return output_path


def _copy_row_style(ws, src_row: int, dst_row: int, max_col: int):
    """テンプレート行のセル書式（罫線・折り返し・フォント等）を別の行に複製する"""
    for col in range(1, max_col + 1):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)
        if src.has_style:
            dst._style = copy.copy(src._style)


def _apply_row_height(ws, row: int, text: str, column_letter: str = 'B'):
    """B列の文字量（全角=2、半角=1）から行の高さを算出して設定する"""
    width = ws.column_dimensions[column_letter].width or 50.0
    lines = 0
    for part in str(text or '').split('\n'):
        units = sum(2 if ord(ch) > 127 else 1 for ch in part)
        lines += max(1, math.ceil(units / max(10.0, width)))
    height = min(409.0, max(15.0, max(1, lines) * 12.0))
    ws.row_dimensions[row].height = height


def generate_review_record_chinese(llm_service, points: List[PointOutItem],
                                   source_filename: str, review_date: datetime,
                                   output_dir: str = UPLOAD_DIR) -> Optional[str]:
    """
    中国語版AIReviewRecordを生成する
    （RecordListの指摘本文（B列）のみ中国語に翻訳し、他のシート・文言は日本語のまま）
    """
    descriptions = _translate_descriptions(
        llm_service, [p.description for p in points]
    )
    if descriptions is None:
        logger.warning("指摘の中国語翻訳に失敗したため、中国語版は生成しません")
        return None
    return generate_review_record(
        points, source_filename, review_date, output_dir,
        descriptions=descriptions, filename_suffix="_CN",
    )


def _translate_descriptions(llm_service, texts: List[str],
                            batch_size: int = 15) -> Optional[List[str]]:
    """指摘本文のリストを簡体字中国語に翻訳する（失敗時はNone）"""
    if not texts:
        return []

    system_prompt = """あなたは日本語から簡体字中国語への技術翻訳者です。
入力されたJSON配列の各文字列を簡体字中国語に翻訳し、同じ要素数・同じ順序のJSON配列のみを出力してください。
- 型番・数値・記号・ASCIIのコード名/信号名はそのまま維持する
- 内容を追加・省略せず、指摘の意味を正確に伝える
- 出力はJSON配列のみ（説明文やコードブロック囲みは不要）"""

    translated: List[str] = []
    for start in range(0, len(texts), batch_size):
        batch = texts[start:start + batch_size]
        user_prompt = (
            "以下のJSON配列の各要素を簡体字中国語に翻訳してください：\n"
            + json.dumps(batch, ensure_ascii=False)
        )
        try:
            completion = llm_service._call_llm(
                system_prompt, user_prompt,
                label="AIReviewRecord中国語翻訳", thinking_enabled=False,
            )
            raw = llm_service._get_response_content(completion, "translate")
            json_str = llm_service._extract_json(raw)
            data = json.loads(json_str) if json_str else None
        except Exception as e:
            logger.error(f"中国語翻訳に失敗: {e}")
            return None
        if not isinstance(data, list) or len(data) != len(batch):
            logger.error(f"中国語翻訳結果の形式が不正: {str(raw)[:200]}")
            return None
        translated.extend(str(x) for x in data)
    return translated


def _extract_doc_name(filename: str) -> str:
    """
    从文件名中提取资料名
    例如: 【管理L5】【共通制御】指令調停部_SWRA.xlsx → 管理L5】【共通制御】指令調停部_SWRA
    去掉最外层的【】和扩展名
    """
    # 去掉扩展名
    name = os.path.splitext(filename)[0]
    
    # 如果文件名以【开头，去掉第一个【和对应的】
    if name.startswith("【"):
        # 找到第一个】的位置
        first_close = name.find("】")
        if first_close > 0:
            # 保留【xxx】后面的部分（包含后续的【】）
            name = name[first_close + 1:]
            # 如果剩余部分还以【开头，保留它
            # 例如 【管理L5】【共通制御】指令調停部_SWRA → 【共通制御】指令調停部_SWRA
    
    return name.strip()


def _read_management_set(wb: openpyxl.Workbook) -> Dict:
    """
    从ManagementSet sheet读取原因区分和子原因选项
    
    Returns:
        {
            "cause_categories": ["内容確認・Contents Confirmation", ...],
            "sub_causes": {
                "内容確認・Contents Confirmation": ["仕様の内容確認不足", ...],
                ...
            }
        }
    """
    result = {
        "cause_categories": [],
        "sub_causes": {}
    }
    
    # 查找ManagementSet sheet
    ws_mgmt = None
    for sheet_name in wb.sheetnames:
        if "ManagementSet" in sheet_name or "management" in sheet_name.lower():
            ws_mgmt = wb[sheet_name]
            break
    
    if ws_mgmt is None:
        logger.warning("没有找到ManagementSet sheet，使用默认映射")
        return result
    
    logger.info(f"找到ManagementSet sheet: {ws_mgmt.title}")
    
    # 读取所有单元格值，寻找原因区分和子原因
    cause_categories = []
    current_cause = None
    sub_causes_for_current = []
    
    for row in ws_mgmt.iter_rows(min_row=1, max_row=ws_mgmt.max_row, max_col=ws_mgmt.max_column):
        for cell in row:
            if cell.value is None:
                continue
            val = str(cell.value).strip()
            
            # 检查是否是原因区分值（包含・的日英双语格式）
            if '・' in val and any(kw in val for kw in ['Confirmation', 'Definition', 'Requirement', 'Information', 'Miswriting', 'Project']):
                cause_categories.append(val)
                current_cause = val
                sub_causes_for_current = []
            
            # 检查是否是子原因（在原因区分下面的行）
            elif current_cause and val and len(val) > 2 and '・' not in val:
                # 可能是子原因描述
                if val not in cause_categories:
                    sub_causes_for_current.append(val)
    
    # 构建子原因映射
    # 需要更精确地读取：按行扫描，原因区分行后面紧跟的行是子原因
    sub_cause_map = {}
    for row_idx in range(1, ws_mgmt.max_row + 1):
        row_values = []
        for col_idx in range(1, ws_mgmt.max_column + 1):
            cell_val = ws_mgmt.cell(row=row_idx, column=col_idx).value
            if cell_val:
                row_values.append(str(cell_val).strip())
        
        for val in row_values:
            if val in cause_categories:
                current_cause = val
                sub_cause_map[current_cause] = []
                # 读取后续行的子原因
                for sub_row_idx in range(row_idx + 1, min(row_idx + 10, ws_mgmt.max_row + 1)):
                    sub_row_vals = []
                    for col_idx in range(1, ws_mgmt.max_column + 1):
                        sub_val = ws_mgmt.cell(row=sub_row_idx, column=col_idx).value
                        if sub_val:
                            sub_row_vals.append(str(sub_val).strip())
                    
                    # 如果这一行有原因区分值，说明到了下一个分类，停止
                    if any(sv in cause_categories for sv in sub_row_vals):
                        break
                    
                    # 否则添加为子原因
                    for sv in sub_row_vals:
                        if sv and sv not in cause_categories and len(sv) > 2:
                            sub_cause_map[current_cause].append(sv)
                break
    
    result["cause_categories"] = cause_categories
    result["sub_causes"] = sub_cause_map
    
    return result


def _match_cause_category(category: str, available_options: List[str]) -> str:
    """
    将AI输出的category匹配到ManagementSet中的原因区分选项
    
    Args:
        category: AI输出的category值（来自skill的cause_category）
        available_options: ManagementSet中可用的原因区分选项列表
        
    Returns:
        匹配到的原因区分选项，如果无法匹配则返回原始category
    """
    if not available_options:
        # 没有ManagementSet数据，直接使用映射表
        return CAUSE_CATEGORY_MAP.get(category, category)
    
    # 精确匹配
    if category in available_options:
        return category
    
    # 部分匹配：检查category是否包含某个选项的关键部分
    for option in available_options:
        # 提取日文部分和英文部分
        if '・' in option:
            parts = option.split('・')
            jp_part = parts[0]
            en_part = parts[1] if len(parts) > 1 else ""
            
            # 检查category是否包含日文或英文部分
            if jp_part in category or en_part in category:
                return option
    
    # 无法匹配，返回原始值
    logger.warning(f"无法匹配原因区分: category='{category}', available={available_options}")
    return category


def _select_sub_cause(description: str, sub_cause_list: List[str]) -> str:
    """
    根据指摘内容智能选择最相关的子原因
    
    Args:
        description: 指摘内容描述
        sub_cause_list: 可用的子原因列表
        
    Returns:
        最相关的子原因，如果无法判断则返回第一个
    """
    if not sub_cause_list:
        return ""
    
    # 关键词匹配：关键词 → 可能的子原因列表（使用正式的子原因名称）
    keyword_map = {
        # 内容確認相关
        "質問": "外部から作成成果物の質問",
        "確認": ["未明確内容の未確認（バグ/課題発生原因になる）", "未明確内容の未確認（バグ/課題発生原因にならない）"],
        # 要件定義の不備相关
        "理解不足": ["ベースソース理解不足", "上位関連資料理解不足", "背景知識理解不足", "開発プラットフォーム理解不足"],
        "漏れ": ["機能・条件・処理の設計漏れ", "異常系の処理漏れ"],
        "設計漏れ": "機能・条件・処理の設計漏れ",
        "異常系": "異常系の処理漏れ",
        "誤記": ["ドキュメント作成時の誤記（バグ/課題発生原因になる）", "ドキュメント作成時の誤記（バグ/課題発生原因にならない）"],
        "不完全": ["作成成果物の記載不完全（バグ/課題発生原因になる）", "作成成果物の記載不完全（バグ/課題発生原因にならない）"],
        "不適切": ["作成成果物の内容表現不適切（バグ/課題発生原因になる）", "作成成果物の内容表現不適切（バグ/課題発生原因にならない）"],
        "既存帳票": ["既存帳票の問題（バグ/課題発生原因になる）", "既存帳票の問題（バグ/課題発生原因にならない）"],
        # 要求自体の不備相关
        "外部": ["外部から入手資料の問題", "外部から情報の誤伝達・未伝達"],
        "誤伝達": "外部から情報の誤伝達・未伝達",
        "未伝達": "外部から情報の誤伝達・未伝達",
        # 情報(プロジェクト)相关
        "伝達": ["PJ内情報の未伝達・誤伝達（バグ/課題発生原因になる）", "PJ内情報の未伝達・誤伝達（バグ/課題発生原因にならない）"],
        "不一致": ["情報理解の不一致（バグ/課題発生原因になる）", "情報理解の不一致（バグ/課題発生原因にならない）"],
        "仕様変更": "レビュー中仕様変更",
        # 記述ミス相关
        "日本語": "作成成果物の日本語ミス",
        "トレーサビリティ": "トレーサビリティ番号関連の問題",
        "チェックリスト": "チェックリスト関連の問題",
        "ミス": ["ドキュメント作成時の誤記（バグ/課題発生原因にならない）", "作成成果物の日本語ミス"],
        "誤字": "ドキュメント作成時の誤記（バグ/課題発生原因にならない）",
        "脱字": "ドキュメント作成時の誤記（バグ/課題発生原因にならない）",
        "表記": "作成成果物の内容表現不適切（バグ/課題発生原因にならない）",
    }
    
    # 尝试关键词匹配
    for keyword, matched_sub_causes in keyword_map.items():
        if keyword in description:
            if isinstance(matched_sub_causes, list):
                for sc in matched_sub_causes:
                    if sc in sub_cause_list:
                        return sc
            else:
                if matched_sub_causes in sub_cause_list:
                    return matched_sub_causes
    
    # 无法匹配，返回第一个子原因
    return sub_cause_list[0] if sub_cause_list else ""


def get_severity_display(severity: str) -> str:
    """将severity转换为Excel显示格式"""
    return SEVERITY_MAP.get(severity, "中・Medium")