#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""T07 & T08 验收测试：不规则 SWRA 方眼紙折叠、25 列无截断、删除线 <del>、粘性表头与左侧合并延续、跨行骨架抽取。"""

import openpyxl
from openpyxl.styles import Border, Font, PatternFill, Side

from backend.contracts import BlockLayoutType, StageParserProtocol
from backend.plugins.parsers.swra_openpyxl_parser import SWRAOpenpyxlParser


def _thin_border() -> Border:
    thin = Side(border_style="thin", color="000000")
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def _create_complex_swra_xlsx(path):
    wb = openpyxl.Workbook()

    # Sheet 1: 隐藏 Sheet（应被跳过）
    ws_hidden = wb.active
    ws_hidden.title = "非表示メモ"
    ws_hidden.sheet_state = "hidden"
    ws_hidden["A1"] = "SECRET_SHOULD_BE_SKIPPED"

    # Sheet 2: 不规则方眼紙 + 25 列数据 + 2层表头 + 跨行合并父级 + 删除线
    ws = wb.create_sheet(title="2.状態遷移仕様")
    hdr_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    border = _thin_border()

    # 顶部无边框自由文本说明（应独立切为 Block 1）
    ws["A1"] = "本シートは通信異常時の状態遷移要件を定義する。"

    # 空2行（Row 2, 3 空）后开始带边框方眼紙大表（Row 4~5 为双层表头，跨至第 22 列 V！）
    # B4:C5 合并 = 機能分類；D4:I4 合并 = 入力条件；J4:V5 合并 = 出力動作（第 15 列以后！）
    ws["B4"] = "機能分類"
    ws.merge_cells("B4:C5")
    ws["D4"] = "入力条件"
    ws.merge_cells("D4:I4")
    ws["D5"] = "CAN信号"
    ws.merge_cells("D5:F5")
    ws["G5"] = "継続時間"
    ws.merge_cells("G5:I5")
    ws["J4"] = "出力動作"
    ws.merge_cells("J4:O5")
    ws["P4"] = "異常時フェールセーフ（第16列以降）"
    ws.merge_cells("P4:V5")

    for r in (4, 5):
        for c in range(2, 23):
            cell = ws.cell(row=r, column=c)
            cell.fill = hdr_fill
            cell.border = border
            cell.font = Font(bold=True)

    # 数据行 Row 6 ~ Row 25（共 20 行，满足 >=15 行生成跨行紧凑骨架）
    # 左侧父级分类 B6:C25 跨 20 行合并！
    ws["B6"] = "通信異常検知親カテゴリ"
    ws.merge_cells("B6:C25")

    for idx, r in enumerate(range(6, 26), start=1):
        ws.cell(row=r, column=4, value=f"SIG_CAN_ERR_{idx:02d}")
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)

        t_cell = ws.cell(row=r, column=7, value="100ms" if idx == 1 else f"{idx * 10}ms")
        if idx == 1:
            t_cell.font = Font(strike=True)  # 删除线测试
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)

        ws.cell(row=r, column=10, value=f"トルク制限モード遷移_{idx}_" + ("仕様記述詳細" * 10))
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=15)

        # 第 16~22 列关键字段（旧版 pandas iloc[:, :15] 会把这里全砍掉！）
        ws.cell(row=r, column=16, value=f"FAILSAFE_COL16_VALUE_{idx:02d}")
        ws.merge_cells(start_row=r, start_column=16, end_row=r, end_column=22)

        for c in range(2, 23):
            ws.cell(row=r, column=c).border = border

    wb.save(path)
    wb.close()


def test_swra_parser_protocol_no_truncation_strike_sticky_header_and_skeleton(tmp_path):
    xlsx_path = tmp_path / "通信制御_SWRA.xlsx"
    _create_complex_swra_xlsx(xlsx_path)

    parser = SWRAOpenpyxlParser()
    assert isinstance(parser, StageParserProtocol)
    assert parser.can_handle("通信制御_SWRA.xlsx") is True
    assert parser.can_handle("パルス再生_SWI成績書.xlsx") is False

    # 故意设置较小的 chunk_max_chars 强制触发超长表分片，验证第 2 片保留多级表头与左侧父级合并文本！
    res = parser.parse(str(xlsx_path), "通信制御_SWRA.xlsx", chunk_max_chars=2600)

    # 1. 非表示 Sheet 必须被跳过
    assert "非表示メモ" not in res.global_digest_text
    assert all(c.sheet_name != "非表示メモ" for c in res.chunks)

    # 2. 找出状态迁移表的分片
    matrix_chunks = [c for c in res.chunks if c.layout_type == BlockLayoutType.state_matrix]
    assert len(matrix_chunks) >= 2, f"期望触发多分片，实际仅 {len(matrix_chunks)} 片"

    joined = "\n".join(c.text_content for c in matrix_chunks)
    # 3. 验证第 16 列之后的数据完整保留，绝不截断
    assert "FAILSAFE_COL16_VALUE_01" in joined
    assert "FAILSAFE_COL16_VALUE_20" in joined
    # 4. 验证删除线转为 <del>
    assert "<del>100ms</del>" in joined
    # 5. 验证第 2 分片头部依然完整冻结了双层 <th> 表头，并且延续了跨行合并的左侧父分类
    part2 = matrix_chunks[1]
    assert "<th" in part2.text_content
    assert "機能分類" in part2.text_content
    assert "異常時フェールセーフ（第16列以降）" in part2.text_content
    assert "通信異常検知親カテゴリ" in part2.text_content

    # 6. 验证跨行紧凑骨架表已生成
    assert len(res.sheet_skeletons) == 1
    assert res.sheet_skeletons[0].sheet_name == "2.状態遷移仕様"
    assert res.sheet_skeletons[0].row_count == 20
    assert "SIG_CAN_ERR_20" in res.sheet_skeletons[0].skeleton_html


def test_swra_opc_root_relative_drawings_theme_white_and_empty_merge_alignment(tmp_path):
    """验证 openpyxl 根相对 OPC 路径图形提取、Theme 0 白色填充不误判为表头、空合并单元格不引发右侧列左移。"""
    import zipfile
    from openpyxl.styles.colors import Color

    xlsx_path = tmp_path / "opc_shape_merge_SWRA.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "1.ブロック仕様"
    border = _thin_border()

    # 表头 B2, C2, D2（灰色底纹）
    hdr_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    ws["B2"] = "項目1"
    ws["C2"] = "項目2"
    ws["D2"] = "項目3"
    for c in (2, 3, 4):
        ws.cell(row=2, column=c).fill = hdr_fill
        ws.cell(row=2, column=c).border = border
        ws.cell(row=2, column=c).font = Font(bold=True)

    # 数据行 3：全部设置了 Excel 默认 Theme 0 白色背景（不应误判为 <th> 表头！）
    white_theme_fill = PatternFill(fill_type="solid", fgColor=Color(theme=0, tint=0.0))
    ws["B3"] = "SWR-01"
    ws["C3"] = "通常値"
    ws["D3"] = "100ms"
    for c in (2, 3, 4):
        ws.cell(row=3, column=c).fill = white_theme_fill
        ws.cell(row=3, column=c).border = border

    # 数据行 4：A4:C4 为空合并单元格（A 列甚至不在 active_cols=[2,3,4] 中！），D4 有数据
    # 修复前 B4/C4 被跳过不输出 <td>，导致 D4 左移到第 1 列；修复后必须输出 <td c="A4" colspan="2"></td><td c="D4">200ms</td>
    ws.merge_cells("A4:C4")
    ws["D4"] = "200ms"
    for c in (2, 3, 4):
        ws.cell(row=4, column=c).fill = white_theme_fill
        ws.cell(row=4, column=c).border = border

    wb.save(xlsx_path)
    wb.close()

    # 向 xlsx 注入标准 openpyxl 根相对路径（Target="/xl/drawings/drawing1.xml"）的悬浮流程图文本框
    with zipfile.ZipFile(xlsx_path, "a") as zf:
        zf.writestr(
            "xl/worksheets/_rels/sheet1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
            'Target="/xl/drawings/drawing1.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/drawings/drawing1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>2</xdr:col><xdr:row>2</xdr:row></xdr:from>"
            "<xdr:sp><xdr:txBody><a:p><a:r><a:t>FLOWCHART_WATCHDOG_TIMEOUT_50MS</a:t></a:r></a:p></xdr:txBody></xdr:sp>"
            "</xdr:twoCellAnchor>"
            "</xdr:wsDr>",
        )

    parser = SWRAOpenpyxlParser()
    res = parser.parse(str(xlsx_path), "opc_shape_merge_SWRA.xlsx")
    assert len(res.chunks) == 1
    html_out = res.chunks[0].text_content

    # 1. 根相对 OPC 路径的悬浮图形文本被 100% 提取
    assert "FLOWCHART_WATCHDOG_TIMEOUT_50MS" in html_out
    assert "C3付近" in html_out
    # 2. Theme 0 白色填充的数据行 3、4 严格保持为 <td> 而非 <th>
    assert '<tr r="3"><td c="B3">SWR-01</td>' in html_out
    # 3. 空合并格 A4:C4 输出 colspan="2" 占位格，使 D4 严格对齐在第 3 逻辑列
    assert '<tr r="4"><td c="A4" colspan="2"></td><td c="D4">200ms</td></tr>' in html_out
