#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
T19 管理员离线 CLI 工具（二）：带软溯源与 2 席位示例擂台的增量 Skill 蒸馏器。
严格遵循 docs/DESIGN.md 第 3.3 节离线增量蒸馏 4 条硬规范：
1. 每条规则标题下方写入单行 HTML 软溯源注释：
   `<!-- lineage: sample_ids=[...] | sources=[文件名#Sheet名!行区间] | hit_count=N -->`
2. 人工锁定保护（`[LOCKED]`）：含 `[LOCKED]` 的规则正文与检测条件严禁被自动化改写，
   仅允许累加 `hit_count` 及溯源 ID；
3. 多账票三路增量归并 + 2 席位示例擂台制：每条规则上限严格为最多 2 个 NG->OK 正例 + 最多 2 个免责反例；
4. 默认输出 `skill.candidate.md` 并打印变更摘要，传入 `--apply` 才覆盖 `skill.md`；
   支持 `--export-xlsx` 导出供 Domain Leader 开会评审的纯文本对照表。
"""

import argparse
import json
import logging
import os
import re
import sys
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import openpyxl

from backend.config import DB_PATH, DOMAIN_SKILLS_DIR, now_cst
from backend.core.feedback_store import FeedbackStore
from backend.database import DatabaseManager

logger = logging.getLogger(__name__)

MAX_POSITIVE_EXAMPLES = 2
MAX_NEGATIVE_EXAMPLES = 2

_RULE_HEADING_RE = re.compile(r"^###\s+(?:ルール\s+)?([A-Z0-9_]+-\d+)\s*(?:[:：]\s*|\s+)(.+)$")
_LINEAGE_RE = re.compile(
    r"<!--\s*lineage:\s*sample_ids=\[(.*?)\]\s*\|\s*sources=\[(.*?)\]\s*\|\s*hit_count=(\d+)\s*-->"
)


@dataclass
class DistilledRule:
    rule_id: str
    title: str
    is_locked: bool = False
    cause_category: str = "要件定義の不備・Inadequate Requirement Definition"
    checkpoints: List[str] = field(default_factory=list)
    positive_examples: List[str] = field(default_factory=list)
    negative_examples: List[str] = field(default_factory=list)
    sample_ids: List[str] = field(default_factory=list)
    sources: List[str] = field(default_factory=list)
    hit_count: int = 1
    locked_raw_body: Optional[str] = None
    raw_heading_line: Optional[str] = None

    def format_lineage_comment(self) -> str:
        sids = ", ".join(dict.fromkeys(self.sample_ids))
        srcs = ", ".join(dict.fromkeys(self.sources[:6]))
        return f"<!-- lineage: sample_ids=[{sids}] | sources=[{srcs}] | hit_count={self.hit_count} -->"

    def render_markdown(self) -> str:
        if self.is_locked and self.raw_heading_line:
            heading = self.raw_heading_line.rstrip()
            if "[LOCKED]" not in heading:
                heading = f"{heading} [LOCKED]"
        else:
            clean_title = self.title.replace("[LOCKED]", "").strip()
            heading = f"### ルール {self.rule_id}：{clean_title}".rstrip()
            if self.is_locked:
                heading = f"{heading} [LOCKED]"
        lineage = self.format_lineage_comment()
        if self.is_locked and self.locked_raw_body is not None:
            return f"{heading}\n{lineage}\n{self.locked_raw_body.strip()}\n"

        clean_cause = self.cause_category.strip().strip("`")
        lines = [heading, lineage]
        cps = self.checkpoints[:6]
        if len(cps) == 1:
            lines.append(f"- **判定条件**：{cps[0]}")
        else:
            lines.append("- **判定条件**：")
            for cp in cps:
                lines.append(f"  - {cp}")
        lines.append(f"- **原因区分**：`{clean_cause}`")
        lines.append("- **正例（NG → OK）**：")
        for idx, ex in enumerate(self.positive_examples[:MAX_POSITIVE_EXAMPLES], start=1):
            lines.append(f"  - 例{idx}：{ex}")
        if not self.positive_examples:
            lines.append("  - 例1：（過去指摘に基づき記載漏れ・曖昧表現を具体化すること）")
        if self.negative_examples:
            lines.append("- **免責反例（指摘しない OK ケース）**：")
            for idx, neg in enumerate(self.negative_examples[:MAX_NEGATIVE_EXAMPLES], start=1):
                lines.append(f"  - 反例{idx}：{neg}")
        return "\n".join(lines) + "\n"


def _domain_prefix(domain_id: str) -> str:
    clean = re.sub(r"[^A-Za-z0-9]", "", domain_id or "DOM").upper()
    return (clean[:3] or "DOM")


def _extract_tokens(text: str) -> Set[str]:
    if not text:
        return set()
    raw = re.findall(r"[A-Za-z0-9_\-]{2,}|[\u3040-\u30ff\u4e00-\u9fff]{2,}", text)
    toks: Set[str] = set()
    for t in raw:
        tl = t.lower()
        toks.add(tl)
        if len(tl) >= 3 and re.search(r"[\u3040-\u30ff\u4e00-\u9fff]", tl):
            for i in range(0, min(len(tl) - 1, 20)):
                toks.add(tl[i : i + 2])
    return toks


def _rule_similarity(rule: DistilledRule, observation: str, cause: str) -> float:
    r_text = f"{rule.title} {' '.join(rule.checkpoints)} {' '.join(rule.positive_examples)}"
    t1 = _extract_tokens(r_text)
    t2 = _extract_tokens(observation)
    if not t1 or not t2:
        return 0.0
    inter = len(t1 & t2)
    denom = max(1, min(len(t1), len(t2)))
    lex = inter / denom
    cause_bonus = 0.12 if (cause and rule.cause_category and cause.split("・")[0] == rule.cause_category.split("・")[0]) else 0.0
    return min(1.0, lex + cause_bonus)


def parse_existing_skill_md(md_text: str) -> Tuple[str, List[DistilledRule], List[str]]:
    """
    解析既有 `skill.md`：返回 `(header_preamble, rules, global_disclaimers)`。
    完整保留 `[LOCKED]` 规则的原始正文，防止后续增量归并破坏人工定稿内容。
    """
    if not md_text or not md_text.strip():
        return "", [], []

    lines = md_text.splitlines()
    header_lines: List[str] = []
    rules: List[DistilledRule] = []
    global_disclaimers: List[str] = []

    in_rules = False
    in_global_disclaimer = False
    cur_rule: Optional[DistilledRule] = None
    cur_body_lines: List[str] = []

    def _flush_rule():
        nonlocal cur_rule, cur_body_lines
        if cur_rule is None:
            return
        raw_body = "\n".join(cur_body_lines).strip()
        if cur_rule.is_locked:
            cur_rule.locked_raw_body = raw_body
        # 提取结构化字段用于相似度计算和增量合并（完全兼容出厂 skill.md 与历史候选格式）
        mode = None
        for ln in cur_body_lines:
            s = ln.strip()
            if not s:
                continue
            m_cause = re.match(r"^-\s*\*\*原因区分\*\*\s*[:：]\s*(.+)$", s)
            if m_cause:
                cur_rule.cause_category = m_cause.group(1).strip().strip("`")
                mode = None
                continue
            m_cond = re.match(r"^-\s*\*\*(?:判定条件|確認要点|チェック観点)\*\*\s*[:：]?\s*(.*)$", s)
            if m_cond:
                inline_cp = m_cond.group(1).strip()
                if inline_cp:
                    cur_rule.checkpoints.append(inline_cp)
                mode = "cp"
                continue
            if re.match(r"^-\s*\*\*(?:正例|NG|代表例)", s):
                mode = "pos"
                continue
            if re.match(r"^-\s*\*\*(?:免責反例|誤指摘防止|免責)", s):
                mode = "neg"
                continue
            if s.startswith("- "):
                item_txt = s[2:].strip()
                item_txt = re.sub(r"^(?:例|反例)\d+\s*[:：]\s*", "", item_txt)
                if mode == "cp":
                    cur_rule.checkpoints.append(item_txt)
                elif mode == "pos":
                    # 出厂 skill.md 中「- NG：...」与下一行「- OK：...」成对出现时合并为 1 个正例席位
                    if (
                        re.match(r"^OK\s*[:：]", item_txt, re.IGNORECASE)
                        and cur_rule.positive_examples
                        and re.match(r"^NG\s*[:：]", cur_rule.positive_examples[-1], re.IGNORECASE)
                        and "→" not in cur_rule.positive_examples[-1]
                    ):
                        cur_rule.positive_examples[-1] = f"{cur_rule.positive_examples[-1]} → {item_txt}"
                    else:
                        cur_rule.positive_examples.append(item_txt)
                elif mode == "neg":
                    cur_rule.negative_examples.append(item_txt)
                else:
                    cur_rule.checkpoints.append(item_txt)
        cur_rule.positive_examples = cur_rule.positive_examples[:MAX_POSITIVE_EXAMPLES]
        cur_rule.negative_examples = cur_rule.negative_examples[:MAX_NEGATIVE_EXAMPLES]
        rules.append(cur_rule)
        cur_rule = None
        cur_body_lines = []

    for ln in lines:
        s = ln.strip()
        if s.startswith("## 誤指摘防止・共通免責条件"):
            _flush_rule()
            in_rules = False
            in_global_disclaimer = True
            continue

        m_head = _RULE_HEADING_RE.match(s)
        if m_head:
            _flush_rule()
            in_rules = True
            in_global_disclaimer = False
            rid = m_head.group(1).strip()
            title = m_head.group(2).strip()
            is_locked = "[LOCKED]" in title
            cur_rule = DistilledRule(rule_id=rid, title=title, is_locked=is_locked, raw_heading_line=s)
            continue

        if in_global_disclaimer:
            if s.startswith("- "):
                global_disclaimers.append(s[2:].strip())
            continue

        if not in_rules:
            header_lines.append(ln)
            continue

        if cur_rule is not None:
            m_lin = _LINEAGE_RE.search(s)
            if m_lin:
                sids = [x.strip() for x in m_lin.group(1).split(",") if x.strip()]
                srcs = [x.strip() for x in m_lin.group(2).split(",") if x.strip()]
                cur_rule.sample_ids = sids
                cur_rule.sources = srcs
                cur_rule.hit_count = max(1, int(m_lin.group(3)))
                continue
            cur_body_lines.append(ln)

    _flush_rule()
    return "\n".join(header_lines).strip(), rules, global_disclaimers


def _make_ng_ok_example(sample: Dict[str, Any]) -> str:
    obs = (sample.get("observation") or "").strip().replace("\n", " ")[:110]
    cm = (sample.get("countermeasure") or "").strip().replace("\n", " ")[:110]
    diff = (sample.get("diff_summary") or "").strip().replace("\n", " ")[:100]
    layout = sample.get("layout_type") or "table"
    if cm:
        return f"[{layout}] NG: {obs} → OK: {cm}"
    if diff and "退化" not in diff and "未検出" not in diff:
        return f"[{layout}] NG: {obs} → 修正差分: {diff}"
    return f"[{layout}] NG: {obs} → OK: 仕様根拠・数値・例外時動作を明記"


def _make_rule_title(sample: Dict[str, Any]) -> str:
    obs = (sample.get("observation") or "").strip().replace("\n", " ")
    # 截取首句作为简洁规则名
    first_clause = re.split(r"[。、\.\n]", obs)[0].strip()
    return first_clause[:36] if first_clause else "仕様整合性・記載漏れ検査"


def _next_rule_id(domain_id: str, existing_rules: Sequence[DistilledRule]) -> str:
    prefix = _domain_prefix(domain_id)
    for r in existing_rules:
        if "-" in r.rule_id:
            cand_prefix = r.rule_id.rsplit("-", 1)[0].strip()
            if cand_prefix:
                prefix = cand_prefix
                break
    max_num = 0
    for r in existing_rules:
        m = re.search(r"-(\d+)$", r.rule_id)
        if m:
            max_num = max(max_num, int(m.group(1)))
    return f"{prefix}-{max_num + 1:02d}"


def _update_arena_examples(examples: List[str], new_ex: str, max_slots: int) -> bool:
    """2 席位示例擂台制：未满直接入列；满 2 个时若新例版式互补且更精炼则替换第 2 席位。"""
    if not new_ex:
        return False
    if any(new_ex[:40] == e[:40] for e in examples):
        return False
    if len(examples) < max_slots:
        examples.append(new_ex)
        return True
    # 满席擂台：优先保留不同版式或更简洁的新例到第 2 席位
    layout_new = new_ex.split("]")[0] if new_ex.startswith("[") else ""
    layout_0 = examples[0].split("]")[0] if examples[0].startswith("[") else ""
    if (layout_new and layout_new != layout_0) or (len(new_ex) < len(examples[-1])):
        examples[-1] = new_ex
        return True
    return False


def distill_domain_skill(
    domain_id: str,
    db_path: str = DB_PATH,
    domain_skills_dir: str = DOMAIN_SKILLS_DIR,
    apply: bool = False,
    offline_only: bool = True,
    llm_client: Optional[Any] = None,
    export_xlsx_path: Optional[str] = None,
) -> Dict[str, Any]:
    """
    执行单 Domain 的增量 Skill 蒸馏（三路归并 + [LOCKED] 保护 + 2 席位擂台 + 软溯源注释）。
    """
    db = DatabaseManager(db_path=db_path)
    fb_store = FeedbackStore(db=db)

    with db.transaction() as conn:
        rows = conn.execute(
            """
            SELECT * FROM svn_aligned_samples
            WHERE domain_id = ? AND check_scope != 'external_unreviewable'
            ORDER BY created_at ASC, sample_id ASC
            """,
            (domain_id,),
        ).fetchall()
    samples = [dict(r) for r in rows]
    rejected_feedback = fb_store.get_rejected_feedback_examples(domain_id, limit=30)

    domain_dir = os.path.join(domain_skills_dir, domain_id)
    os.makedirs(domain_dir, exist_ok=True)
    skill_md_path = os.path.join(domain_dir, "skill.md")
    candidate_md_path = os.path.join(domain_dir, "skill.candidate.md")
    manifest_path = os.path.join(domain_dir, "manifest.json")

    if not os.path.exists(manifest_path):
        with open(manifest_path, "w", encoding="utf-8") as mf:
            json.dump(
                {
                    "domain_id": domain_id,
                    "display_name": domain_id,
                    "description": f"{domain_id} 業務Domain自動蒸留スキル",
                    "keywords": [domain_id],
                    "is_default": False,
                    "version": "1.0.0",
                },
                mf,
                ensure_ascii=False,
                indent=2,
            )

    existing_text = ""
    if os.path.exists(skill_md_path):
        with open(skill_md_path, "r", encoding="utf-8") as f:
            existing_text = f.read()

    header, rules, global_disclaimers = parse_existing_skill_md(existing_text)
    if not header:
        header = (
            f"# {domain_id} 業務Domainレビュースキル\n\n"
            "過去のSVNレビュー実績および現場の誤指摘フィードバックから増分蒸留された業務ルールです。\n"
            "タイトルに `[LOCKED]` を付与したルールは自動蒸留による上書きから保護されます。\n\n"
            "## 業務検査ルール"
        )

    stats = {
        "domain_id": domain_id,
        "input_svn_samples": len(samples),
        "input_rejected_feedback": len(rejected_feedback),
        "merged_homogeneous": 0,
        "extended_subcondition": 0,
        "added_new_rules": 0,
        "locked_preserved": sum(1 for r in rules if r.is_locked),
        "added_negative_examples": 0,
        "output_path": skill_md_path if apply else candidate_md_path,
    }

    # 1. 处理正向 SVN 样本（三路增量归并 + 2 席位擂台）并记录 sample_id -> rule 映射以便落库
    sample_rule_bindings: Dict[str, Dict[str, Any]] = {}
    distilled_ts = now_cst().isoformat()

    for sample in samples:
        sid = sample["sample_id"]
        src = f"{sample['doc_name']}#{sample['sheet_name']}!{sample['coord_range']}"
        obs = sample["observation"]
        cause = sample["cause_category"] or "要件定義の不備・Inadequate Requirement Definition"

        if sample.get("is_rejected_by_dev"):
            neg_txt = f"SVN却下事例（{src}）: {obs[:90]} → 免責理由: {(sample.get('countermeasure') or '仕様通り')[:90]}"
            matched_neg_rule = _attach_negative_example(rules, global_disclaimers, neg_txt, obs, cause)
            sample_rule_bindings[sid] = {
                "rule_id": matched_neg_rule.rule_id if matched_neg_rule else "GLOBAL_DISCLAIMER",
                "rule_title": matched_neg_rule.title if matched_neg_rule else "共通免責条件",
                "binding_type": "negative_example",
                "domain_id": domain_id,
                "distilled_at": distilled_ts,
            }
            stats["added_negative_examples"] += 1
            continue

        # 查找最相似的既有规则
        best_rule: Optional[DistilledRule] = None
        best_sim = 0.0
        for r in rules:
            sim = _rule_similarity(r, obs, cause)
            if sim > best_sim:
                best_sim = sim
                best_rule = r

        new_ex = _make_ng_ok_example(sample)

        if best_rule is not None and best_sim >= 0.45:
            # 路径 1：完全同质规则合并
            if sid not in best_rule.sample_ids:
                best_rule.sample_ids.append(sid)
                best_rule.hit_count += 1
            if src not in best_rule.sources:
                best_rule.sources.append(src)
            if not best_rule.is_locked:
                _update_arena_examples(best_rule.positive_examples, new_ex, MAX_POSITIVE_EXAMPLES)
            sample_rule_bindings[sid] = {
                "rule_id": best_rule.rule_id,
                "rule_title": best_rule.title,
                "binding_type": "merged_homogeneous",
                "similarity": round(best_sim, 3),
                "domain_id": domain_id,
                "distilled_at": distilled_ts,
            }
            stats["merged_homogeneous"] += 1
        elif best_rule is not None and best_sim >= 0.22:
            # 路径 2：同主题子条件扩展
            if sid not in best_rule.sample_ids:
                best_rule.sample_ids.append(sid)
                best_rule.hit_count += 1
            if src not in best_rule.sources:
                best_rule.sources.append(src)
            if not best_rule.is_locked:
                cp_text = f"追加観点: {obs[:100]}"
                if not any(cp_text[:30] in c for c in best_rule.checkpoints):
                    best_rule.checkpoints.append(cp_text)
                _update_arena_examples(best_rule.positive_examples, new_ex, MAX_POSITIVE_EXAMPLES)
            sample_rule_bindings[sid] = {
                "rule_id": best_rule.rule_id,
                "rule_title": best_rule.title,
                "binding_type": "extended_subcondition",
                "similarity": round(best_sim, 3),
                "domain_id": domain_id,
                "distilled_at": distilled_ts,
            }
            stats["extended_subcondition"] += 1
        else:
            # 路径 3：全新盲区 -> 末尾追加新规则编号
            title = _make_rule_title(sample)
            checkpoint = f"{obs[:120]}（対策指針: {(sample.get('countermeasure') or '仕様根拠と数値条件を明記')[:100]}）"
            if not offline_only and llm_client is not None:
                try:
                    llm_obj, _ = llm_client.call_json_with_retry(
                        system_prompt="過去指摘から汎用レビュールール1件をJSON {\"title\": \"...\", \"checkpoint\": \"...\"} で抽象化してください。",
                        user_prompt=f"指摘: {obs}\n対策: {sample.get('countermeasure', '')}\n差分: {sample.get('diff_summary', '')}",
                        label=f"Distill:{sid}",
                        expect_list=False,
                    )
                    if isinstance(llm_obj, dict):
                        title = str(llm_obj.get("title") or title)[:40]
                        checkpoint = str(llm_obj.get("checkpoint") or checkpoint)[:160]
                except Exception as exc:
                    logger.warning("LLM 规则抽象降级为离线提取 (%s): %s", sid, exc)

            new_rule = DistilledRule(
                rule_id=_next_rule_id(domain_id, rules),
                title=title,
                is_locked=False,
                cause_category=cause,
                checkpoints=[checkpoint],
                positive_examples=[new_ex],
                negative_examples=[],
                sample_ids=[sid],
                sources=[src],
                hit_count=1,
            )
            rules.append(new_rule)
            sample_rule_bindings[sid] = {
                "rule_id": new_rule.rule_id,
                "rule_title": new_rule.title,
                "binding_type": "new_rule",
                "similarity": 1.0,
                "domain_id": domain_id,
                "distilled_at": distilled_ts,
            }
            stats["added_new_rules"] += 1

    # 2. 处理 Web 前端采集的「誤指摘」人工反例反馈
    feedback_rule_bindings: List[Tuple[str, str]] = []
    for fb in rejected_feedback:
        desc = (fb.get("description") or "").strip()[:90]
        reason = (fb.get("reject_reason") or "運用上問題なし").strip()[:100]
        loc = (fb.get("location") or "").strip()
        neg_txt = f"現場誤指摘（{loc}）: {desc} → 免責理由: {reason}"
        matched_fb_rule = _attach_negative_example(rules, global_disclaimers, neg_txt, desc, fb.get("category") or "")
        if fb.get("point_id") and matched_fb_rule is not None:
            feedback_rule_bindings.append((f"{domain_id}#{matched_fb_rule.rule_id}", fb["point_id"]))
        stats["added_negative_examples"] += 1

    # 2.5 将「规则 <-> 原指摘 <-> 原账票」的对应关系持久化回写至 SQLite svn_aligned_samples.atomic_rule_json
    if sample_rule_bindings or (apply and feedback_rule_bindings):
        with db.transaction() as conn:
            for sid, bind_meta in sample_rule_bindings.items():
                bind_payload = dict(bind_meta)
                bind_payload["status"] = "applied" if apply else "candidate"
                conn.execute(
                    "UPDATE svn_aligned_samples SET atomic_rule_json = ? WHERE sample_id = ?",
                    (json.dumps(bind_payload, ensure_ascii=False), sid),
                )
            if apply and feedback_rule_bindings:
                for rule_ref_val, pid in feedback_rule_bindings:
                    conn.execute(
                        "UPDATE review_points SET rule_ref = COALESCE(rule_ref, ?) WHERE point_id = ?",
                        (rule_ref_val, pid),
                    )

    # 3. 拼装输出 Markdown
    rendered_parts = [header.rstrip(), ""]
    for r in rules:
        rendered_parts.append(r.render_markdown().rstrip())
        rendered_parts.append("")
    if global_disclaimers:
        rendered_parts.append("## 誤指摘防止・共通免責条件")
        for d in list(dict.fromkeys(global_disclaimers))[:12]:
            rendered_parts.append(f"- {d}")
        rendered_parts.append("")

    final_md = "\n".join(rendered_parts).rstrip() + "\n"
    out_path = skill_md_path if apply else candidate_md_path
    with open(out_path, "w", encoding="utf-8", newline="\n") as f:
        f.write(final_md)

    # 4. 可选导出供 Domain Leader 开会评审的 Excel 对照表
    if export_xlsx_path:
        export_lineage_xlsx(domain_id, rules, samples, export_xlsx_path)
        stats["exported_xlsx"] = os.path.abspath(export_xlsx_path)

    stats["total_rules"] = len(rules)
    return stats


def _attach_negative_example(
    rules: List[DistilledRule],
    global_disclaimers: List[str],
    neg_txt: str,
    probe_text: str,
    cause: str,
) -> Optional[DistilledRule]:
    best_rule: Optional[DistilledRule] = None
    best_sim = 0.0
    for r in rules:
        if r.is_locked:
            continue
        sim = _rule_similarity(r, probe_text, cause)
        if sim > best_sim:
            best_sim = sim
            best_rule = r
    if best_rule is not None and best_sim >= 0.20:
        _update_arena_examples(best_rule.negative_examples, neg_txt, MAX_NEGATIVE_EXAMPLES)
        return best_rule
    if not any(neg_txt[:35] == g[:35] for g in global_disclaimers):
        global_disclaimers.append(neg_txt)
    return None


def export_lineage_xlsx(
    domain_id: str,
    rules: Sequence[DistilledRule],
    samples: Sequence[Dict[str, Any]],
    output_path: str,
) -> str:
    """导出 Domain Skill 规则与 SQLite 原始样本软溯源对照表（全部单元格纯文本 '@' 格式）。"""
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "SkillRules_Lineage"
    headers1 = [
        "domain_id",
        "rule_id",
        "locked",
        "title",
        "cause_category",
        "hit_count",
        "sample_ids",
        "sources",
        "checkpoints",
        "positive_examples",
        "negative_examples",
    ]
    ws1.append(headers1)
    for r in rules:
        ws1.append(
            [
                domain_id,
                r.rule_id,
                "LOCKED" if r.is_locked else "",
                r.title,
                r.cause_category,
                str(r.hit_count),
                ", ".join(r.sample_ids),
                " ; ".join(r.sources),
                "\n".join(r.checkpoints),
                "\n".join(r.positive_examples[:MAX_POSITIVE_EXAMPLES]),
                "\n".join(r.negative_examples[:MAX_NEGATIVE_EXAMPLES]),
            ]
        )

    ws2 = wb.create_sheet("SVN_SourceSamples")
    headers2 = [
        "sample_id",
        "doc_name",
        "sheet_name",
        "coord_range",
        "layout_type",
        "check_scope",
        "is_rejected_by_dev",
        "cause_category",
        "observation",
        "countermeasure",
        "diff_summary",
    ]
    ws2.append(headers2)
    for s in samples:
        ws2.append(
            [
                str(s.get("sample_id") or ""),
                str(s.get("doc_name") or ""),
                str(s.get("sheet_name") or ""),
                str(s.get("coord_range") or ""),
                str(s.get("layout_type") or ""),
                str(s.get("check_scope") or ""),
                str(s.get("is_rejected_by_dev") or 0),
                str(s.get("cause_category") or ""),
                str(s.get("observation") or ""),
                str(s.get("countermeasure") or ""),
                str(s.get("diff_summary") or ""),
            ]
        )

    for ws in (ws1, ws2):
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    cell.value = str(cell.value)
                cell.number_format = "@"

    wb.save(output_path)
    wb.close()
    return output_path


def _build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Domain Skill 增量蒸馏器（带软溯源注释、[LOCKED] 保护与 2 席位示例擂台）")
    p.add_argument("--domain", required=True, help="目标业务 Domain ID（例如 memory_mgmt）")
    p.add_argument("--db", default=DB_PATH, help=f"SQLite 数据库路径（默认: {DB_PATH}）")
    p.add_argument("--domain-skills-dir", default=DOMAIN_SKILLS_DIR, help="domain_skills 根目录")
    p.add_argument("--apply", action="store_true", help="正式覆盖写入 skill.md（默认写入 skill.candidate.md）")
    p.add_argument("--offline-only", action="store_true", help="纯离线启发式归并，不调用远端 LLM")
    p.add_argument("--export-xlsx", default=None, help="导出供 Domain Leader 开会评审的溯源对照 Excel 路径")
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
            logger.warning("初始化 LLMClient 失败，回退至离线增量蒸馏: %s", exc)

    res = distill_domain_skill(
        domain_id=args.domain,
        db_path=args.db,
        domain_skills_dir=args.domain_skills_dir,
        apply=args.apply,
        offline_only=args.offline_only,
        llm_client=llm_client,
        export_xlsx_path=args.export_xlsx,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
