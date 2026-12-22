#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
T19 专项测试：
1. SVN 历史三件套离线对齐 + 多账票（第1张 -> 第2张）增量蒸馏：
   - 验证 [LOCKED] 人工锁保护规则正文绝不被篡改；
   - 验证同质规则合并后单条规则正例数 <= 2（2 席位擂台）；
   - 验证每条规则均附带 <!-- lineage: ... --> 软溯源注释，且运行时 DomainSkillProvider 自动剥离；
   - 验证 --export-xlsx 导出的纯文本 '@' 对照表可读且无日期篡改。
2. L5ExcelExporter 降级生成与超 30 行自动溢出复制行校验。
3. backtest_runner 离线 Mock 盲测跑分并生成 Markdown Precision/Recall 报告。
"""

import os
import re
import openpyxl

from backend.config import now_cst
from backend.contracts import LLMCallResult, PointOutItem, ReviewSession, ReviewStatus
from backend.core.feedback_store import FeedbackStore
from backend.database import DatabaseManager
from backend.plugins.exporters.l5_excel_exporter import L5ExcelExporter
from backend.plugins.skills.domain_skill_provider import DomainSkillProvider
from backend.tools.backtest_runner import run_backtest
from backend.tools.skill_distiller import distill_domain_skill, parse_existing_skill_md
from backend.tools.svn_aligner import align_triplet_to_db


def _build_swra_triplet(base_dir: str, tag: str, row5_before: str, row5_after: str, obs1: str, cm1: str, obs2: str = "", cm2: str = ""):
    before_p = os.path.join(base_dir, f"{tag}_before_SWRA.xlsx")
    after_p = os.path.join(base_dir, f"{tag}_after_SWRA.xlsx")
    rec_p = os.path.join(base_dir, f"{tag}_ReviewRecord.xlsx")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "2.メモリ仕様"
    ws["B4"] = "要件ID"; ws["C4"] = "要件内容"
    ws["B5"] = "SWR-101"; ws["C5"] = row5_before
    ws["B6"] = "SWR-102"; ws["C6"] = "RAM起動時初期化は全領域を0クリアする"
    wb.save(before_p); wb.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "2.メモリ仕様"
    ws["B4"] = "要件ID"; ws["C4"] = "要件内容"
    ws["B5"] = "SWR-101"; ws["C5"] = row5_after
    ws["B6"] = "SWR-102"; ws["C6"] = "RAM起動時初期化は全領域を0クリアする"
    wb.save(after_p); wb.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RecordList"
    ws.append(["No", "場所", "指摘内容", "原因区分", "対応内容"])
    ws.append([1, "2.メモリ仕様 行5", obs1, "要件定義の不備・Inadequate Requirement Definition", cm1])
    if obs2:
        ws.append([2, "2.メモリ仕様 行6", obs2, "記述ミス・Miswriting", cm2])
    wb.save(rec_p); wb.close()
    return before_p, rec_p, after_p


def test_incremental_two_doc_distillation_locked_and_arena(tmp_path):
    db_path = str(tmp_path / "distill.db")
    skills_root = str(tmp_path / "domain_skills")

    # 预先放入 1 条经 Domain Leader 人工拍板锁定的 [LOCKED] 规则
    mem_dir = tmp_path / "domain_skills" / "memory_mgmt"
    mem_dir.mkdir(parents=True)
    locked_body = (
        "- **原因区分**: 要件定義の不備・Inadequate Requirement Definition\n"
        "- **確認要点**:\n"
        "  - EEPROM書込み処理ではCRC16と二重バッファによる瞬断保護を必ず明記すること\n"
        "- **NG → OK 代表例（最大2件）**:\n"
        "  - 例1: [table] NG: EEPROM瞬断時は適切に処理する → OK: CRC16検証失敗時に初期値0x00へ復旧する"
    )
    (mem_dir / "skill.md").write_text(
        "# memory_mgmt 業務Domainレビュースキル\n\n## 業務検査ルール\n\n"
        "### MEM-01 EEPROM瞬断保護と復旧初期値 [LOCKED]\n"
        "<!-- lineage: sample_ids=[INIT-01] | sources=[初期定義] | hit_count=1 -->\n"
        f"{locked_body}\n",
        encoding="utf-8",
    )

    # 第 1 张账票入库并 --apply 蒸馏
    b1, r1, a1 = _build_swra_triplet(
        str(tmp_path),
        "doc1",
        "EEPROM書込み時の瞬断対策は適切に処理する",
        "EEPROM書込み時はCRC16と二重バッファ切替を行い異常時は初期値0x00へ復旧する",
        "EEPROM書込み時の瞬断対策と復旧初期値が曖昧です",
        "CRC16検証と二重バッファ復旧初期値0x00を追記",
        "DMA転送バッファの4バイトアライメント制約が未記載です",
        "4バイト境界アライメント制約を追記",
    )
    align_triplet_to_db("memory_mgmt", r1, a1, before_path=b1, db_path=db_path, offline_only=True)
    res1 = distill_domain_skill(
        "memory_mgmt",
        db_path=db_path,
        domain_skills_dir=skills_root,
        apply=True,
        offline_only=True,
    )
    assert res1["total_rules"] >= 2

    # 第 2 张账票入库（包含与 DMA 规则同质的样本 + 1 条相似样本测试 2 席位擂台上限）
    b2, r2, a2 = _build_swra_triplet(
        str(tmp_path),
        "doc2",
        "DMA転送バッファ配置は任意アドレスとする",
        "DMA転送バッファは4バイトアライメント境界に配置しサイズ上限を1024byteとする",
        "DMA転送バッファの4バイトアライメント制約と上限サイズが未記載です",
        "4バイトアライメント境界と1024byte上限を明記",
        "DMA転送バッファの4バイトアライメント制約チェック条件が抜けています",
        "DMA転送バッファ4バイト境界チェックを明記",
    )
    align_triplet_to_db("memory_mgmt", r2, a2, before_path=b2, db_path=db_path, offline_only=True)

    # 额外在 SQLite review_points 中写入 1 条现场「誤指摘」反馈
    db = DatabaseManager(db_path=db_path)
    fb = FeedbackStore(db=db)
    sess = ReviewSession(
        id="S-FB-01",
        files=["mem.xlsx"],
        domain_ids=["common_base", "memory_mgmt"],
        points=[
            PointOutItem(
                id="P-FP-01",
                category="記述ミス・Miswriting",
                severity="低",
                location="2.メモリ仕様 行6",
                description="RAM起動時初期化のゼロクリア手順が省略されています",
                suggestion="手順を追記",
                status=ReviewStatus.pending,
            )
        ],
    )
    fb.save_session(sess)
    fb.update_point_status("S-FB-01", "P-FP-01", ReviewStatus.incorrect, "共通スタートアップルーチン仕様で定義済み")

    export_xlsx = str(tmp_path / "memory_lineage_review.xlsx")
    res2 = distill_domain_skill(
        "memory_mgmt",
        db_path=db_path,
        domain_skills_dir=skills_root,
        apply=False,
        offline_only=True,
        export_xlsx_path=export_xlsx,
    )
    cand_path = mem_dir / "skill.candidate.md"
    assert cand_path.exists()
    cand_text = cand_path.read_text(encoding="utf-8")

    # 断言 1：[LOCKED] 规则定义正文 100% 未被改写，且 hit_count 已累加
    assert locked_body in cand_text
    _, parsed_rules, _ = parse_existing_skill_md(cand_text)
    mem01 = [r for r in parsed_rules if r.rule_id == "MEM-01"][0]
    assert mem01.is_locked is True
    assert mem01.hit_count >= 2

    # 断言 2：每条规则正例 <= 2，反例 <= 2，且每条规则均有 <!-- lineage: ... -->
    assert len(re.findall(r"<!--\s*lineage:", cand_text)) == len(parsed_rules)
    for r in parsed_rules:
        assert len(r.positive_examples) <= 2
        assert len(r.negative_examples) <= 2

    # 断言 3：DomainSkillProvider 加载运行时 Prompt 时自动剥离全部 lineage 注释
    (mem_dir / "skill.md").write_text(cand_text, encoding="utf-8")
    provider = DomainSkillProvider(domain_skills_dir=skills_root)
    packs = provider.load_domain_packs(["memory_mgmt"])
    assert len(packs) == 1
    assert "<!-- lineage:" not in packs[0].skill_markdown

    # 断言 4：--export-xlsx 导出的溯源 Excel 存在且全单元格为纯文本 '@'
    assert os.path.exists(export_xlsx)
    wb = openpyxl.load_workbook(export_xlsx)
    assert wb.sheetnames == ["SkillRules_Lineage", "SVN_SourceSamples"]
    assert wb["SkillRules_Lineage"].cell(row=2, column=2).number_format == "@"
    wb.close()
    assert res2["added_negative_examples"] >= 1


def test_l5_exporter_fallback_and_overflow_rows(tmp_path):
    class _MockCN:
        def call_json_with_retry(self, system_prompt, user_prompt, label="", **kwargs):
            idx = user_prompt.find("[")
            arr = __import__("json").loads(user_prompt[idx:])
            return [f"[中]{x}" for x in arr], LLMCallResult("[]", 10, 10, 0.1, 100.0)

    points = [
        PointOutItem(
            id=f"P-{i}",
            category="記述ミス・Miswriting",
            severity="中",
            location=f"Sheet1 行{i + 10}",
            description=f"テスト指摘 {i}",
            suggestion=f"修正案 {i}",
        )
        for i in range(35)
    ]
    exporter = L5ExcelExporter(template_path=str(tmp_path / "missing_tpl.xlsx"), llm_client=_MockCN())
    art = exporter.export(points, "sample_SWRA.xlsx", now_cst(), str(tmp_path), generate_chinese=True)
    assert os.path.exists(art.jp_excel_path)
    assert art.cn_excel_path and os.path.exists(art.cn_excel_path)

    wb = openpyxl.load_workbook(art.jp_excel_path)
    rec_sheet_name = [s for s in wb.sheetnames if "RecordList" in s][0]
    ws = wb[rec_sheet_name]
    # 35 条指摘均已完整写入（突破传统 30 行模板上限）
    all_vals = [
        str(ws.cell(row=r, column=c).value)
        for r in range(1, ws.max_row + 1)
        for c in range(1, ws.max_column + 1)
        if ws.cell(row=r, column=c).value is not None
    ]
    assert any("テスト指摘 34" in v for v in all_vals)
    wb.close()


def test_backtest_runner_offline_mock_report(tmp_path):
    b1, r1, _ = _build_swra_triplet(
        str(tmp_path),
        "bt",
        "EEPROM書込み時の瞬断対策は適切に処理する",
        "CRC16検証と二重バッファ復旧初期値0x00を追記",
        "EEPROM書込み時の瞬断対策と復旧初期値が曖昧です",
        "CRC16検証と復旧初期値0x00を追記",
    )

    class _MockBacktestLLM:
        def call_json_with_retry(self, system_prompt, user_prompt, label="", **kwargs):
            return [
                {
                    "category": "要件定義の不備・Inadequate Requirement Definition",
                    "severity": "高",
                    "location": "2.メモリ仕様 行5 (C5)",
                    "description": "EEPROM書込み時の瞬断対策が曖昧で復旧初期値が未定義です",
                    "suggestion": "CRC16検証と復旧初期値0x00を明記してください",
                }
            ], LLMCallResult("[]", 80, 40, 0.1, 400.0)

    out_md = str(tmp_path / "backtest_report.md")
    res = run_backtest(
        before_path=b1,
        record_path=r1,
        domain_ids=["common_base", "memory_mgmt"],
        llm_client=_MockBacktestLLM(),
        out_md_path=out_md,
        vote_samples=1,
        enable_cross_row_pass=False,
        enable_critic_pass=False,
    )
    assert res["tp"] == 1
    assert res["recall"] == 1.0
    assert os.path.exists(out_md)
    report_txt = open(out_md, "r", encoding="utf-8").read()
    assert "Precision" in report_txt and "Recall" in report_txt


def test_factory_skill_format_upgrade_and_db_rule_lineage_writeback(tmp_path):
    """验证出厂格式（### ルール XX-01：...）无损保留、新规则自动续号，且规则↔原指摘↔原账票映射回写至 SQLite。"""
    import json
    import shutil
    from backend.config import DOMAIN_SKILLS_DIR
    from backend.contracts import BlockLayoutType, DocumentParseResult, DocumentStage, ParsedChunk
    from domain_skills.common_base.hard_rules import check_hard_rules

    db_path = str(tmp_path / "factory_lineage.db")
    skills_root = tmp_path / "domain_skills"
    mem_dir = skills_root / "memory_mgmt"
    mem_dir.mkdir(parents=True)
    shutil.copyfile(os.path.join(DOMAIN_SKILLS_DIR, "memory_mgmt", "skill.md"), str(mem_dir / "skill.md"))

    b1, r1, a1 = _build_swra_triplet(
        str(tmp_path),
        "fac1",
        "EEPROM書込み途中の瞬断対策は特になし",
        "EEPROM書込み時はCRC32検証と二重バンク復旧初期値0xFFを実施する",
        "EEPROM書込み途中の電源断（瞬断）発生時のCRC検知と復旧値が欠落しています",
        "CRC32と二重バンク復旧初期値0xFFを追記",
        "スタック消費量計算式の単位（ByteとKB）が混在しており誤記がある",
        "単位をByteに統一",
    )
    align_res = align_triplet_to_db("memory_mgmt", r1, a1, before_path=b1, db_path=db_path, offline_only=True)
    assert align_res["inserted"] == 2

    res = distill_domain_skill(
        "memory_mgmt",
        db_path=db_path,
        domain_skills_dir=str(skills_root),
        apply=True,
        offline_only=True,
    )
    assert res["total_rules"] == 3
    upgraded_md = (mem_dir / "skill.md").read_text(encoding="utf-8")
    assert "### ルール MEM-01：" in upgraded_md
    assert "### ルール MEM-02：" in upgraded_md
    assert "### ルール MEM-03：" in upgraded_md

    # 验证 SQLite svn_aligned_samples.atomic_rule_json 已建立规则↔原指摘↔原账票关系
    db = DatabaseManager(db_path=db_path)
    with db.connect() as conn:
        rows = conn.execute(
            "SELECT sample_id, doc_name, sheet_name, atomic_rule_json FROM svn_aligned_samples"
        ).fetchall()
    assert len(rows) == 2
    for row in rows:
        assert row["doc_name"] == "fac1_before_SWRA.xlsx"
        assert row["atomic_rule_json"] is not None
        binding = json.loads(row["atomic_rule_json"])
        assert binding["status"] == "applied"
        assert binding["rule_id"].startswith("MEM-")

    # 验证硬规则 HR-02（日文紧邻 TBD）与 HR-03（仅剩 <del> 或全空的孤立要件ID行）检出且 UUID 幂等
    chunk = ParsedChunk(
        chunk_id="c1",
        label="S1",
        source_file="doc.xlsx",
        sheet_name="S1",
        stage=DocumentStage.swra,
        layout_type=BlockLayoutType.condition_action_table,
        text_content=(
            '<table>'
            '<tr r="4"><th c="B4">要件ID</th><th c="C4">仕様</th></tr>'
            '<tr r="5"><td c="B5">SWR-001</td><td c="C5">初期値TBD未定とする</td></tr>'
            '<tr r="6"><td c="B6">SWR-002</td><td c="C6"><del>旧仕様テキスト</del></td></tr>'
            '</table>'
        ),
    )
    pr = DocumentParseResult(
        source_file="doc.xlsx",
        stage=DocumentStage.swra,
        global_digest_text="概要",
        chunks=[chunk],
    )
    hp1 = check_hard_rules(pr)
    hp2 = check_hard_rules(pr)
    refs = {p.rule_ref for p in hp1}
    assert "common_base#HR-02" in refs
    assert "common_base#HR-03" in refs
    assert [p.id for p in hp1] == [p.id for p in hp2]
