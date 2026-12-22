#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
T19 管理员离线 CLI 工具（三）：历史盲测跑分与分阶段开关对比评估器 (`backtest_runner.py`)。
使用真实的 SWRAOpenpyxlParser + DomainSkillProvider + SWRAReviewPipeline 对留存的“修改前 SWRA”
执行盲测，并与真实人工 ReviewRecord.xlsx 逐条匹配，输出包含 Precision / Recall / F1 的
Markdown 对比报告（支持在命令行覆盖 VOTE_SAMPLES / ENABLE_CRITIC_PASS / ENABLE_CROSS_ROW_PASS）。
"""

import argparse
import json
import logging
import os
import re
import threading
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from backend.config import (
    ACTIVE_MODEL_PROFILE,
    DB_PATH,
    DOMAIN_SKILLS_DIR,
    ENABLE_CRITIC_PASS,
    ENABLE_CROSS_ROW_PASS,
    LAYOUT_CHECKLISTS_DIR,
    VOTE_SAMPLES,
    now_cst,
)
from backend.contracts import PipelineExecutionContext, PointOutItem
from backend.plugins.parsers.swra_openpyxl_parser import SWRAOpenpyxlParser
from backend.plugins.pipelines.swra_pipeline import SWRAReviewPipeline
from backend.plugins.skills.domain_skill_provider import DomainSkillProvider
from backend.tools.svn_aligner import HistoricalReviewItem, parse_review_record_excel

logger = logging.getLogger(__name__)


def _extract_row_nums(text: str) -> Set[int]:
    rows: Set[int] = set()
    for m in re.finditer(r"(?:行\s*(\d+)|(\d+)\s*行|\b[A-Z]{1,3}(\d{1,5})\b)", text or ""):
        for g in m.groups():
            if g and g.isdigit():
                rows.add(int(g))
    return rows


def _bigrams(text: str) -> Set[str]:
    clean = re.sub(r"\s+", "", (text or "").lower())
    if len(clean) < 2:
        return {clean} if clean else set()
    return {clean[i : i + 2] for i in range(len(clean) - 1)}


def _match_score(pred: PointOutItem, gt: HistoricalReviewItem) -> float:
    score = 0.0
    p_rows = _extract_row_nums(pred.location)
    g_rows = _extract_row_nums(f"{gt.location_hint} {gt.observation}")
    if p_rows and g_rows:
        if any(abs(pr - gr) <= 2 for pr in p_rows for gr in g_rows):
            score += 0.45

    b1 = _bigrams(f"{pred.description} {pred.suggestion}")
    b2 = _bigrams(f"{gt.observation} {gt.countermeasure}")
    if b1 and b2:
        ov = len(b1 & b2) / max(1, min(len(b1), len(b2)))
        score += min(0.55, ov * 0.9)
    return min(1.0, score)


def evaluate_predictions(
    predictions: Sequence[PointOutItem],
    ground_truth: Sequence[HistoricalReviewItem],
    match_threshold: float = 0.28,
) -> Dict[str, Any]:
    """贪心一对一匹配 AI 指摘与人工有效指摘，计算 Precision / Recall / F1。"""
    valid_gt = [g for g in ground_truth if not g.is_rejected_by_dev]
    matched_gt_indices: Set[int] = set()
    matched_pred_indices: Set[int] = set()
    matches: List[Dict[str, Any]] = []

    pair_scores: List[Tuple[float, int, int]] = []
    for pi, p in enumerate(predictions):
        for gi, g in enumerate(valid_gt):
            sc = _match_score(p, g)
            if sc >= match_threshold:
                pair_scores.append((sc, pi, gi))
    pair_scores.sort(key=lambda x: x[0], reverse=True)

    for sc, pi, gi in pair_scores:
        if pi in matched_pred_indices or gi in matched_gt_indices:
            continue
        matched_pred_indices.add(pi)
        matched_gt_indices.add(gi)
        matches.append(
            {
                "score": round(sc, 3),
                "pred_location": predictions[pi].location,
                "pred_description": predictions[pi].description,
                "gt_location": valid_gt[gi].location_hint,
                "gt_observation": valid_gt[gi].observation,
            }
        )

    tp = len(matches)
    fp = len(predictions) - tp
    fn = len(valid_gt) - tp
    precision = round(tp / (tp + fp), 4) if (tp + fp) > 0 else 0.0
    recall = round(tp / (tp + fn), 4) if (tp + fn) > 0 else 0.0
    f1 = round(2 * precision * recall / (precision + recall), 4) if (precision + recall) > 0 else 0.0

    missed_gt = [valid_gt[i] for i in range(len(valid_gt)) if i not in matched_gt_indices]
    extra_preds = [predictions[i] for i in range(len(predictions)) if i not in matched_pred_indices]

    return {
        "tp": tp,
        "fp": fp,
        "fn": fn,
        "total_pred": len(predictions),
        "total_valid_gt": len(valid_gt),
        "precision": precision,
        "recall": recall,
        "f1": f1,
        "matches": matches,
        "missed_gt": missed_gt,
        "extra_preds": extra_preds,
    }


def render_backtest_markdown(
    doc_name: str,
    domain_ids: Sequence[str],
    metrics: Dict[str, Any],
    config_meta: Dict[str, Any],
) -> str:
    lines = [
        f"# SWRA 盲测精度评估报告：{doc_name}",
        "",
        f"- **生成时间 (CST)**: {now_cst().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- **业务 Domain**: `{', '.join(domain_ids)}`",
        f"- **模型配置档**: `{config_meta.get('model_profile', ACTIVE_MODEL_PROFILE)}`",
        f"- **演进开关配置**: `VOTE_SAMPLES={config_meta.get('vote_samples')}` | "
        f"`ENABLE_CROSS_ROW_PASS={config_meta.get('enable_cross_row_pass')}` | "
        f"`ENABLE_CRITIC_PASS={config_meta.get('enable_critic_pass')}`",
        "",
        "## 1. 核心指标汇总",
        "",
        "| 指标 | 数值 |",
        "| :--- | ---: |",
        f"| 人工有效指摘总数 (Valid GT) | {metrics['total_valid_gt']} |",
        f"| AI 输出指摘总数 (Pred) | {metrics['total_pred']} |",
        f"| 命中数 (TP) | {metrics['tp']} |",
        f"| 误报数 (FP) | {metrics['fp']} |",
        f"| 漏报数 (FN) | {metrics['fn']} |",
        f"| **Precision（精准率）** | **{metrics['precision'] * 100:.1f}%** |",
        f"| **Recall（召回率）** | **{metrics['recall'] * 100:.1f}%** |",
        f"| **F1 Score** | **{metrics['f1'] * 100:.1f}%** |",
        "",
        "## 2. 命中明细 (TP)",
        "",
    ]
    if metrics["matches"]:
        for idx, m in enumerate(metrics["matches"], start=1):
            lines.append(
                f"{idx}. (score={m['score']}) **AI** [{m['pred_location']}] {m['pred_description'][:100]} "
                f"⇄ **人工** [{m['gt_location']}] {m['gt_observation'][:100]}"
            )
    else:
        lines.append("- （无命中项）")

    lines.extend(["", "## 3. 漏检人工指摘 (FN - 建议补充进 Domain Skill)", ""])
    if metrics["missed_gt"]:
        for idx, g in enumerate(metrics["missed_gt"], start=1):
            lines.append(f"{idx}. [{g.location_hint}] ({g.cause_category}) {g.observation}")
    else:
        lines.append("- （零漏检）")

    lines.extend(["", "## 4. 额外检出 / 疑似误报 (FP - 可筛选加入免责反例)", ""])
    if metrics["extra_preds"]:
        for idx, p in enumerate(metrics["extra_preds"], start=1):
            lines.append(f"{idx}. [{p.location}] (conf={p.confidence}, votes={p.vote_count}) {p.description}")
    else:
        lines.append("- （零额外检出）")

    return "\n".join(lines) + "\n"


def run_backtest(
    before_path: str,
    record_path: str,
    domain_ids: Sequence[str],
    llm_client: Any,
    out_md_path: Optional[str] = None,
    domain_skills_dir: str = DOMAIN_SKILLS_DIR,
    layout_checklists_dir: str = LAYOUT_CHECKLISTS_DIR,
    vote_samples: int = VOTE_SAMPLES,
    enable_cross_row_pass: bool = ENABLE_CROSS_ROW_PASS,
    enable_critic_pass: bool = ENABLE_CRITIC_PASS,
    thinking_enabled: bool = False,
) -> Dict[str, Any]:
    """执行单份 SWRA 盲测并返回指标与 Markdown 报告正文。"""
    parser = SWRAOpenpyxlParser()
    doc_name = os.path.basename(before_path)
    parse_result = parser.parse(before_path, doc_name)

    skill_provider = DomainSkillProvider(
        domain_skills_dir=domain_skills_dir,
        layout_checklists_dir=layout_checklists_dir,
    )
    packs = skill_provider.load_domain_packs(list(domain_ids))

    pipeline = SWRAReviewPipeline(
        llm_client=llm_client,
        skill_provider=skill_provider,
        enable_cross_row_pass=enable_cross_row_pass,
        enable_critic_pass=enable_critic_pass,
        vote_samples=vote_samples,
    )
    ctx = PipelineExecutionContext(
        review_id=f"BT-{now_cst().strftime('%Y%m%d%H%M%S')}",
        file_index=0,
        filename=doc_name,
        thinking_enabled=thinking_enabled,
        schedule_mode="immediate",
        cancel_event=threading.Event(),
        pause_requested_fn=lambda: False,
    )
    preds = pipeline.execute(parse_result, packs, ctx)
    gt_items = parse_review_record_excel(record_path)
    metrics = evaluate_predictions(preds, gt_items)
    cfg_meta = {
        "model_profile": ACTIVE_MODEL_PROFILE,
        "vote_samples": vote_samples,
        "enable_cross_row_pass": enable_cross_row_pass,
        "enable_critic_pass": enable_critic_pass,
    }
    report_md = render_backtest_markdown(doc_name, domain_ids, metrics, cfg_meta)

    if out_md_path:
        os.makedirs(os.path.dirname(os.path.abspath(out_md_path)), exist_ok=True)
        with open(out_md_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(report_md)

    return {
        "precision": metrics["precision"],
        "recall": metrics["recall"],
        "f1": metrics["f1"],
        "tp": metrics["tp"],
        "fp": metrics["fp"],
        "fn": metrics["fn"],
        "report_md": report_md,
        "out_md_path": os.path.abspath(out_md_path) if out_md_path else None,
    }


def _build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="SWRA 历史盲测跑分器（输出 Precision / Recall / F1 Markdown 报告）")
    p.add_argument("--before", required=True, help="修改前 SWRA Excel 路径")
    p.add_argument("--record", required=True, help="对应真实人工 ReviewRecord Excel 路径")
    p.add_argument("--domains", default="common_base", help="逗号分隔的 Domain ID 列表（如 common_base,memory_mgmt）")
    p.add_argument("--out", default=None, help="输出的 Markdown 报告路径")
    p.add_argument("--vote-samples", type=int, default=VOTE_SAMPLES, help="覆盖多轮投票次数（1 或 5）")
    p.add_argument("--enable-critic", action="store_true", default=ENABLE_CRITIC_PASS, help="启用 Pass-2 Critic 复核")
    p.add_argument("--no-cross-row", action="store_true", help="关闭跨行骨架专审 Pass")
    p.add_argument("--thinking", action="store_true", help="启用模型思考模式")
    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
    args = _build_arg_parser().parse_args(argv)

    from backend.core.llm_client import LLMClient

    domain_ids = [d.strip() for d in args.domains.split(",") if d.strip()]
    res = run_backtest(
        before_path=args.before,
        record_path=args.record,
        domain_ids=domain_ids,
        llm_client=LLMClient(),
        out_md_path=args.out,
        vote_samples=args.vote_samples,
        enable_cross_row_pass=not args.no_cross_row,
        enable_critic_pass=args.enable_critic,
        thinking_enabled=args.thinking,
    )
    print(
        json.dumps(
            {
                "precision": res["precision"],
                "recall": res["recall"],
                "f1": res["f1"],
                "tp": res["tp"],
                "fp": res["fp"],
                "fn": res["fn"],
                "out_md_path": res["out_md_path"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
