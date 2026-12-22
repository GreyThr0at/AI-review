#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
持久化业务 Domain Skill 提供者 (SkillProviderProtocol 实现)：
1. 从 domain_skills/<domain_id>/ 加载 manifest.json + skill.md + 可选 hard_rules.py；
2. 组装推理 Prompt 前自动剥离 <!-- lineage: ... --> 软溯源 HTML 注释，保证运行时零数据库强耦合；
3. 自动从 FeedbackStore 附带最新人工「誤指摘」反例，持续抑制高频误报；
4. 按 BlockLayoutType 从 layout_checklists/ 动态加载轻量级静态版式结构检查清单。
"""

import importlib.util
import json
import logging
import os
import re
from typing import Any, Callable, Dict, List, Optional

from backend.config import DOMAIN_SKILLS_DIR, LAYOUT_CHECKLISTS_DIR
from backend.contracts import (
    SWRA_REVIEWABLE_CAUSES,
    BlockLayoutType,
    DocumentParseResult,
    DomainSkillPack,
    PointOutItem,
)
from backend.core.feedback_store import FeedbackStore
from backend.exceptions import SkillPackNotFoundError

logger = logging.getLogger(__name__)

_LINEAGE_COMMENT_RE = re.compile(r"<!--\s*lineage:.*?-->\s*\n?", re.DOTALL | re.IGNORECASE)


def strip_lineage_comments(markdown_text: str) -> str:
    """运行时剥离 skill.md 中的 <!-- lineage: ... --> 溯源注释以节省 Token 并与数据库解耦。"""
    if not markdown_text:
        return ""
    return _LINEAGE_COMMENT_RE.sub("", markdown_text).strip()


class DomainSkillProvider:
    """持久化业务 Domain Skill 与静态版式清单提供者（遵循 SkillProviderProtocol）。"""

    def __init__(
        self,
        domain_skills_dir: str = DOMAIN_SKILLS_DIR,
        layout_checklists_dir: str = LAYOUT_CHECKLISTS_DIR,
        feedback_store: Optional[FeedbackStore] = None,
    ):
        self.domain_skills_dir = domain_skills_dir
        self.layout_checklists_dir = layout_checklists_dir
        self.feedback_store = feedback_store

    def list_available_domains(self) -> List[Dict[str, Any]]:
        """扫描 domain_skills/ 返回全部可用业务 Domain 元数据列表（默认包排在最前）。"""
        domains: List[Dict[str, Any]] = []
        if not os.path.isdir(self.domain_skills_dir):
            return domains

        for entry in sorted(os.listdir(self.domain_skills_dir)):
            dpath = os.path.join(self.domain_skills_dir, entry)
            manifest_path = os.path.join(dpath, "manifest.json")
            if not os.path.isdir(dpath) or not os.path.isfile(manifest_path):
                continue
            try:
                with open(manifest_path, "r", encoding="utf-8") as fh:
                    meta = json.load(fh)
                domains.append(
                    {
                        "domain_id": str(meta.get("domain_id") or entry),
                        "display_name": str(meta.get("display_name") or entry),
                        "description": str(meta.get("description") or ""),
                        "keywords": list(meta.get("keywords") or []),
                        "is_default": bool(meta.get("is_default", False)),
                    }
                )
            except Exception as exc:
                logger.warning("读取 Domain manifest 失败 (%s): %s", manifest_path, exc)

        domains.sort(key=lambda d: (0 if d["is_default"] else 1, d["domain_id"]))
        return domains

    def match_domains_by_filename(self, filename: str) -> List[str]:
        """根据文件名关键词自动匹配推荐的 domain_id 列表（始终包含 'common_base' 若存在）。"""
        available = self.list_available_domains()
        fname_lower = (filename or "").lower()
        matched: List[str] = []

        for d in available:
            if d["is_default"] or d["domain_id"] == "common_base":
                if d["domain_id"] not in matched:
                    matched.append(d["domain_id"])

        for d in available:
            if d["domain_id"] in matched:
                continue
            for kw in d.get("keywords", []):
                if kw and (kw in (filename or "") or kw.lower() in fname_lower):
                    matched.append(d["domain_id"])
                    break

        return matched

    def load_domain_packs(self, domain_ids: List[str]) -> List[DomainSkillPack]:
        """按 domain_ids 加载对应的业务 Skill 包，自动剥离溯源注释并附带线上误指摘反例。"""
        if not domain_ids:
            domain_ids = self.match_domains_by_filename("")

        packs: List[DomainSkillPack] = []
        seen = set()
        for did in domain_ids:
            if not did or did in seen:
                continue
            seen.add(did)
            dpath = os.path.join(self.domain_skills_dir, did)
            manifest_path = os.path.join(dpath, "manifest.json")
            skill_md_path = os.path.join(dpath, "skill.md")
            if not os.path.isdir(dpath) or not os.path.isfile(skill_md_path):
                raise SkillPackNotFoundError(f"业务 Domain Skill 不存在或缺少 skill.md: {did}")

            meta: Dict[str, Any] = {}
            if os.path.isfile(manifest_path):
                with open(manifest_path, "r", encoding="utf-8") as fh:
                    meta = json.load(fh)

            with open(skill_md_path, "r", encoding="utf-8") as fh:
                raw_md = fh.read()
            clean_md = strip_lineage_comments(raw_md)

            hard_checker = self._load_hard_rule_checker(os.path.join(dpath, "hard_rules.py"), did)
            neg_examples: List[Dict[str, str]] = []
            if self.feedback_store is not None:
                try:
                    neg_examples = self.feedback_store.get_rejected_feedback_examples(
                        domain_id=did,
                        limit=10,
                    )
                except Exception as exc:
                    logger.warning("加载 Domain '%s' 线上誤指摘反例失败: %s", did, exc)

            packs.append(
                DomainSkillPack(
                    domain_id=str(meta.get("domain_id") or did),
                    display_name=str(meta.get("display_name") or did),
                    description=str(meta.get("description") or ""),
                    keywords=list(meta.get("keywords") or []),
                    allowed_causes=list(meta.get("allowed_causes") or SWRA_REVIEWABLE_CAUSES),
                    skill_markdown=clean_md,
                    negative_examples=neg_examples,
                    hard_rule_checker=hard_checker,
                    is_legacy_cause_skill=False,
                )
            )
        return packs

    def get_layout_checklist(self, layout_type: BlockLayoutType) -> str:
        """按子表版式返回 layout_checklists/<layout_type.value>.md 静态检查要点。"""
        if not os.path.isdir(self.layout_checklists_dir):
            return ""
        fpath = os.path.join(self.layout_checklists_dir, f"{layout_type.value}.md")
        if not os.path.isfile(fpath):
            return ""
        with open(fpath, "r", encoding="utf-8") as fh:
            return fh.read().strip()

    @staticmethod
    def _load_hard_rule_checker(
        py_path: str,
        domain_id: str,
    ) -> Optional[Callable[[DocumentParseResult], List[PointOutItem]]]:
        if not os.path.isfile(py_path):
            return None
        try:
            spec = importlib.util.spec_from_file_location(f"domain_hard_rules_{domain_id}", py_path)
            if spec is None or spec.loader is None:
                return None
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            fn = getattr(mod, "check_hard_rules", None)
            if callable(fn):
                return fn
        except Exception as exc:
            logger.error("加载硬规则模块失败 (%s): %s", py_path, exc)
        return None
