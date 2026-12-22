#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
【管理L5】官方模板双语 Excel 导出插件 (ReportExporterProtocol 实现)：
1. 100% 继承 V1 模板渲染逻辑（Cover K3 版号、YYMMDDRecordList、原因区分/子原因映射、超30行样式克隆、自适应行高、中文版 _CN.xlsx 翻译）；
2. 新增无模板优雅降级保护：当本机未放置【管理L5】_AIReviewRecord.xlsx 时，自动以代码构建同列结构的标准工作簿并标记 used_fallback_template=True。
"""

import copy
import json
import logging
import math
import os
from datetime import datetime
from typing import Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from backend.config import RECORD_TEMPLATE_PATH, UPLOAD_DIR
from backend.contracts import ExportArtifactPaths, PointOutItem
from backend.core.llm_client import LLMClient

logger = logging.getLogger(__name__)

TEMPLATE_LAST_DATA_ROW = 35
TABLE_LAST_COLUMN = 17

CAUSE_CATEGORY_MAP = {
    "内容確認・Contents Confirmation": "内容確認・Contents Confirmation",
    "要件定義の不備・Inadequate Requirement Definition": "要件定義の不備・Inadequate Requirement Definition",
    "要求自体の不備・Inadequate Requirement": "要求自体の不備・Inadequate Requirement",
    "情報 (プロジェクト)・Information (Project)": "情報 (プロジェクト)・Information (Project)",
    "記述ミス・Miswriting": "記述ミス・Miswriting",
}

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

SEVERITY_MAP = {
    "高": "高・High",
    "中": "中・Medium",
    "低": "低・Low",
    "High": "高・High",
    "Medium": "中・Medium",
    "Low": "低・Low",
}


def _extract_doc_name(filename: str) -> str:
    name = os.path.splitext(os.path.basename(filename))[0]
    if name.startswith("【"):
        first_close = name.find("】")
        if first_close > 0:
            name = name[first_close + 1 :]
    return name.strip() or "Document"


def _copy_row_style(ws, src_row: int, dst_row: int, max_col: int) -> None:
    for col in range(1, max_col + 1):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)
        if src.has_style:
            dst._style = copy.copy(src._style)


def _apply_row_height(ws, row: int, text: str, column_letter: str = "B") -> None:
    width = ws.column_dimensions[column_letter].width or 50.0
    lines = 0
    for part in str(text or "").split("\n"):
        units = sum(2 if ord(ch) > 127 else 1 for ch in part)
        lines += max(1, math.ceil(units / max(10.0, width)))
    ws.row_dimensions[row].height = min(409.0, max(15.0, max(1, lines) * 12.0))


def _build_fallback_l5_workbook() -> openpyxl.Workbook:
    """当本机未放置【管理L5】_AIReviewRecord.xlsx 模板时，代码构建同列结构的标准工作簿。"""
    wb = openpyxl.Workbook()
    ws_cover = wb.active
    ws_cover.title = "Cover"
    ws_cover["A1"] = "AI Review Record (Fallback Template)"
    ws_cover["J3"] = "Version"
    ws_cover["K3"] = "V1.0"
    ws_cover.merge_cells("K3:L3")

    ws_rec = wb.create_sheet(title="RecordList")
    thin = Side(border_style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    body_align = Alignment(vertical="top", wrap_text=True)

    ws_rec.merge_cells("A4:B4")
    ws_rec.merge_cells("F4:H4")
    ws_rec["A4"] = "AIレビュー"

    headers = [
        "No.",
        "指摘・Observation",
        "状態・Status",
        "重要度・Severity",
        "指摘者",
        "原因区分・Cause Category",
        "子原因・Sub Cause",
        "担当",
        "対策・Countermeasure",
        "",
        "確認結果",
        "完了日",
        "備考",
        "確信度",
        "票数",
        "ルール参照",
        "検出段階",
    ]
    for c_idx, h in enumerate(headers, start=1):
        cell = ws_rec.cell(row=5, column=c_idx, value=h)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_rec.merge_cells("I5:J5")

    col_widths = {"A": 6, "B": 58, "C": 18, "D": 14, "E": 10, "F": 36, "G": 34, "H": 12, "I": 24, "J": 24}
    for col_l, w in col_widths.items():
        ws_rec.column_dimensions[col_l].width = w

    for r_idx in range(6, TEMPLATE_LAST_DATA_ROW + 1):
        ws_rec.cell(row=r_idx, column=1, value=r_idx - 5)
        ws_rec.merge_cells(start_row=r_idx, start_column=9, end_row=r_idx, end_column=10)
        for c_idx in range(1, TABLE_LAST_COLUMN + 1):
            c = ws_rec.cell(row=r_idx, column=c_idx)
            c.border = border
            c.alignment = body_align

    ws_mgmt = wb.create_sheet(title="ManagementSet")
    for idx, cause in enumerate(CAUSE_CATEGORY_MAP.keys(), start=1):
        ws_mgmt.cell(row=idx, column=1, value=cause)

    return wb


def _read_management_set(wb: openpyxl.Workbook) -> List[str]:
    ws_mgmt = None
    for sn in wb.sheetnames:
        if "ManagementSet" in sn or "management" in sn.lower():
            ws_mgmt = wb[sn]
            break
    if ws_mgmt is None:
        return list(CAUSE_CATEGORY_MAP.keys())
    options: List[str] = []
    for row in ws_mgmt.iter_rows(min_row=1, max_row=ws_mgmt.max_row, max_col=ws_mgmt.max_column):
        for cell in row:
            if cell.value is None:
                continue
            val = str(cell.value).strip()
            if "・" in val and any(
                kw in val for kw in ("Confirmation", "Definition", "Requirement", "Information", "Miswriting", "Project")
            ):
                if val not in options:
                    options.append(val)
    return options or list(CAUSE_CATEGORY_MAP.keys())


def _match_cause_category(category: str, available_options: List[str]) -> str:
    if category in available_options:
        return category
    for opt in available_options:
        if "・" in opt:
            jp, en = opt.split("・", 1)
            if (jp and jp in category) or (en and en in category):
                return opt
    return CAUSE_CATEGORY_MAP.get(category, category)


def _select_sub_cause(description: str, sub_cause_list: List[str]) -> str:
    if not sub_cause_list:
        return ""
    keyword_map = {
        "質問": "外部から作成成果物の質問",
        "確認": ["未明確内容の未確認（バグ/課題発生原因になる）", "未明確内容の未確認（バグ/課題発生原因にならない）"],
        "漏れ": ["機能・条件・処理の設計漏れ", "異常系の処理漏れ"],
        "異常系": "異常系の処理漏れ",
        "誤記": ["ドキュメント作成時の誤記（バグ/課題発生原因になる）", "ドキュメント作成時の誤記（バグ/課題発生原因にならない）"],
        "不完全": ["作成成果物の記載不完全（バグ/課題発生原因になる）"],
        "不適切": ["作成成果物の内容表現不適切（バグ/課題発生原因になる）", "作成成果物の内容表現不適切（バグ/課題発生原因にならない）"],
        "日本語": "作成成果物の日本語ミス",
        "トレーサビリティ": "トレーサビリティ番号関連の問題",
        "重複": "トレーサビリティ番号関連の問題",
        "誤字": "ドキュメント作成時の誤記（バグ/課題発生原因にならない）",
        "TBD": "未明確内容の未確認（バグ/課題発生原因になる）",
    }
    for kw, targets in keyword_map.items():
        if kw in description:
            if isinstance(targets, list):
                for sc in targets:
                    if sc in sub_cause_list:
                        return sc
            elif targets in sub_cause_list:
                return targets
    return sub_cause_list[0]


class L5ExcelExporter:
    """【管理L5】官方模板双语 Excel 导出器（遵循 ReportExporterProtocol）。"""

    def __init__(
        self,
        template_path: str = RECORD_TEMPLATE_PATH,
        llm_client: Optional[LLMClient] = None,
    ):
        self.template_path = template_path
        self.llm_client = llm_client

    def export(
        self,
        points: List[PointOutItem],
        source_filename: str,
        review_date: datetime,
        output_dir: str = UPLOAD_DIR,
        generate_chinese: bool = True,
    ) -> ExportArtifactPaths:
        jp_path, used_fallback = self._write_record_workbook(
            points=points,
            source_filename=source_filename,
            review_date=review_date,
            output_dir=output_dir,
            descriptions=None,
            filename_suffix="",
        )
        cn_path: Optional[str] = None
        if generate_chinese and self.llm_client is not None and points:
            translated = self._translate_descriptions([p.description for p in points])
            if translated is not None:
                cn_path, _ = self._write_record_workbook(
                    points=points,
                    source_filename=source_filename,
                    review_date=review_date,
                    output_dir=output_dir,
                    descriptions=translated,
                    filename_suffix="_CN",
                )
        return ExportArtifactPaths(
            jp_excel_path=jp_path,
            jp_excel_filename=os.path.basename(jp_path),
            cn_excel_path=cn_path,
            cn_excel_filename=os.path.basename(cn_path) if cn_path else None,
            used_fallback_template=used_fallback,
        )

    def _write_record_workbook(
        self,
        points: List[PointOutItem],
        source_filename: str,
        review_date: datetime,
        output_dir: str,
        descriptions: Optional[List[str]],
        filename_suffix: str,
    ):
        used_fallback = False
        if self.template_path and os.path.isfile(self.template_path):
            wb = openpyxl.load_workbook(self.template_path)
        else:
            logger.warning("未找到官方模板 %s，自动启用代码标准降级模板生成", self.template_path)
            wb = _build_fallback_l5_workbook()
            used_fallback = True

        for sn in wb.sheetnames:
            if "Cover" in sn or "表紙" in sn:
                wb[sn]["K3"] = "V1.0"
                break

        cause_options = _read_management_set(wb)
        doc_name = _extract_doc_name(source_filename)
        date_str = review_date.strftime("%y%m%d")
        date_display = f"{review_date.year}/{review_date.month}/{review_date.day}"

        ws_record = None
        for sn in wb.sheetnames:
            if "RecordList" in sn:
                ws_record = wb[sn]
                ws_record.title = f"{date_str}RecordList"
                break
        if ws_record is None:
            ws_record = wb.create_sheet(title=f"{date_str}RecordList")

        ws_record.cell(row=4, column=1).value = f"{doc_name} AIレビュー"
        ws_record.cell(row=4, column=3).value = date_display
        ws_record.cell(row=4, column=6).value = f"【管理L5】{doc_name}"

        for i in range(len(points)):
            row_num = 6 + i
            if row_num > TEMPLATE_LAST_DATA_ROW:
                _copy_row_style(ws_record, TEMPLATE_LAST_DATA_ROW, row_num, TABLE_LAST_COLUMN)
                ws_record.merge_cells(start_row=row_num, start_column=9, end_row=row_num, end_column=10)
                ws_record.cell(row=row_num, column=1).value = i + 1

        for i, point in enumerate(points):
            row_num = 6 + i
            base_desc = (
                descriptions[i]
                if descriptions is not None and i < len(descriptions) and descriptions[i]
                else point.description
            )
            desc_text = f"[{point.location}] {base_desc}" if point.location and point.location != "不明" else base_desc
            ws_record.cell(row=row_num, column=2).value = desc_text
            _apply_row_height(ws_record, row_num, desc_text)

            ws_record.cell(row=row_num, column=3).value = "対応待ち・Waiting"
            ws_record.cell(row=row_num, column=4).value = SEVERITY_MAP.get(point.severity, "中・Medium")

            matched_cause = _match_cause_category(point.category, cause_options)
            ws_record.cell(row=row_num, column=6).value = matched_cause

            sub_list = SUB_CAUSE_MAP.get(matched_cause, [])
            if not sub_list:
                for key, vals in SUB_CAUSE_MAP.items():
                    if "・" in key:
                        jp_p, en_p = key.split("・", 1)
                        if (jp_p and jp_p in matched_cause) or (en_p and en_p in matched_cause):
                            sub_list = vals
                            break
            ws_record.cell(row=row_num, column=7).value = (
                _select_sub_cause(point.description, sub_list) if sub_list else "ー"
            )

            if used_fallback:
                ws_record.cell(row=row_num, column=14).value = str(point.confidence)
                ws_record.cell(row=row_num, column=15).value = str(point.vote_count)
                ws_record.cell(row=row_num, column=16).value = point.rule_ref or ""
                ws_record.cell(row=row_num, column=17).value = point.pass_stage

        os.makedirs(output_dir, exist_ok=True)
        out_name = f"【管理L5】{doc_name}_AIReviewRecord{filename_suffix}.xlsx"
        out_path = os.path.join(output_dir, out_name)
        wb.save(out_path)
        wb.close()
        return out_path, used_fallback

    def _translate_descriptions(self, texts: List[str], batch_size: int = 15) -> Optional[List[str]]:
        if not texts or self.llm_client is None:
            return []
        sys_prompt = (
            "あなたは日本語から簡体字中国語への技術翻訳者です。"
            "入力されたJSON配列の各文字列を簡体字中国語に翻訳し、同じ要素数・同じ順序のJSON配列のみ出力してください。"
        )
        translated: List[str] = []
        for start in range(0, len(texts), batch_size):
            batch = texts[start : start + batch_size]
            user_prompt = "以下のJSON配列を翻訳してください：\n" + json.dumps(batch, ensure_ascii=False)
            try:
                data, _ = self.llm_client.call_json_with_retry(
                    system_prompt=sys_prompt,
                    user_prompt=user_prompt,
                    label="AIReviewRecord_CN",
                    thinking_enabled=False,
                    expect_list=True,
                    max_retries=2,
                )
                if not isinstance(data, list) or len(data) != len(batch):
                    return None
                translated.extend(str(x) for x in data)
            except Exception as exc:
                logger.warning("中国語版翻訳スキップ: %s", exc)
                return None
        return translated
