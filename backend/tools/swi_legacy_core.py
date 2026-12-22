#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWI 成绩书解析与嵌套日志包检索核心（完整继承 V1 成熟逻辑并适配 V2 ParsedChunk 契约）。
不导入 old/，保持物理隔离。
"""

import io
import logging
import os
import re
import tempfile
import unicodedata
import uuid
import zipfile
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import openpyxl

from backend.contracts import (
    BlockLayoutType,
    DocumentStage,
    ParsedChunk,
    PointOutItem,
    ReviewStatus,
)

logger = logging.getLogger(__name__)

SWI_SKILL_CAUSE_CATEGORY = "テスト結果報告の不備・Inadequate Test Result Report"
LOG_KEYWORDS = ("ログ", "Log", "log", "エビデンス")
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif")
WAVE_EXTS = (".wgd7", ".wdj7")
MAX_IMAGES_PER_CASE = 4
MAX_WAVES_PER_MODEL = 2
MAX_WAVES_PER_CASE = 3
MAX_WGD7_DATA_LINES = 500
ARCHIVE_EXTS = (".zip", ".7z")

try:
    import py7zr  # noqa: F401

    HAS_PY7ZR = True
except ImportError:
    HAS_PY7ZR = False


@dataclass
class SWICaseRemark:
    group_index: int
    check: str
    remark: str


@dataclass
class SWITestCase:
    sheet_name: str
    row: int
    case_id: str
    swi_id: str
    purpose: str = ""
    requirement: str = ""
    procedure: str = ""
    expected: str = ""
    models: str = ""
    remarks: List[SWICaseRemark] = field(default_factory=list)

    @property
    def log_mentioned(self) -> bool:
        for r in self.remarks:
            for kw in LOG_KEYWORDS:
                if kw in r.remark:
                    return True
            if re.search(r"\.(?:zip|7z|rar|wgd7|wdj7)(?![0-9a-z])", r.remark, re.IGNORECASE):
                return True
        return False

    @property
    def mentioned_log_names(self) -> List[str]:
        names: List[str] = []
        for r in self.remarks:
            names.extend(_extract_log_names(r.remark))
        return names

    @property
    def prefer_models(self) -> set:
        models = set()
        for r in self.remarks:
            for m in re.findall(r"[（(]\s*([BNbn])\s*[)）]", r.check):
                models.add(m.upper())
        return models


def _norm(s: Optional[str]) -> str:
    if s is None:
        return ""
    text = unicodedata.normalize("NFKC", str(s))
    text = text.replace("－", "-").replace("―", "-").replace("−", "-")
    text = re.sub(r"[\s'\"`]+", "", text)
    return text.lower()


_MARKER_TAIL_RE = re.compile(
    r"[-_]*(?:二回目|2回目|三回目|3回目|四回目|4回目|五回目|5回目|六回目|6回目|0[89]\d{2})$"
)
_VERSION_TAIL_RE = re.compile(r"[-_]+v\d+$")


def _strip_markers(s: str) -> str:
    prev = None
    while prev != s:
        prev = s
        m = _MARKER_TAIL_RE.search(s)
        if m and m.end() == len(s):
            s = s[: m.start()]
            continue
        m = _VERSION_TAIL_RE.search(s)
        if m and m.end() == len(s):
            s = s[: m.start()]
            continue
        m = re.search(r"[-_]+[BNbn]$", s)
        if m:
            s = s[: m.start()]
    return s


def _sheet_keys(sheet_name: Optional[str]) -> List[str]:
    keys: List[str] = []
    ns = _norm(sheet_name)
    if ns:
        keys.append(ns)
    for m in re.finditer(r"[（(]([^（）()]+)[）)]", sheet_name or ""):
        k = _norm(m.group(1))
        if k and k not in keys:
            keys.append(k)
    return keys


def _cell_str(v) -> str:
    return "" if v is None else str(v).strip()


def _extract_log_names(text: str) -> List[str]:
    if not text:
        return []
    names: List[str] = []
    for m in re.finditer(r"[0-9A-Za-z_\-．.\uFF0D]+\.(?:zip|7z|rar)", text, re.IGNORECASE):
        tok = m.group(0)
        if tok not in names:
            names.append(tok)
    for m in re.finditer(r"(?:ログ|[Ll]og|エビデンス)\s*[:：]?\s*\n?\s*([0-9A-Za-z_\-．.\uFF0D]+)", text):
        tok = m.group(1).rstrip("：:、。")
        if tok and _norm(tok) not in (_norm(n) for n in names) and tok not in names:
            names.append(tok)
    return names


def _truncate(text: str, limit: int = 1500) -> str:
    if not text:
        return ""
    return text if len(text) <= limit else text[:limit] + "\n…（以下省略）"


def list_swi_sheets_from_bytes(data: bytes) -> List[str]:
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        sheets = []
        for ws in wb.worksheets:
            if ws.sheet_state != "visible" or "テスト項目" not in ws.title:
                continue
            has_header = False
            for row in ws.iter_rows(min_row=1, max_row=30, min_col=2, max_col=2, values_only=True):
                v = row[0]
                if v and "テスト項目ID" in str(v):
                    has_header = True
                    break
            if has_header:
                sheets.append(ws.title)
        return sheets
    finally:
        wb.close()


def read_swi_test_cases(
    file_path: str,
    filename: str,
    selected_sheets: Optional[List[str]] = None,
) -> List[SWITestCase]:
    cases: List[SWITestCase] = []
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        for ws in wb.worksheets:
            if ws.sheet_state != "visible" or "テスト項目" not in ws.title:
                continue
            if selected_sheets is not None and ws.title not in selected_sheets:
                continue
            try:
                cases.extend(_read_sheet_cases(ws))
            except Exception as exc:
                logger.error("SWI sheet '%s' 解析失败: %s", ws.title, exc)
    finally:
        wb.close()
    return cases


def _read_sheet_cases(ws) -> List[SWITestCase]:
    header_row = None
    for r in range(1, 31):
        v = _cell_str(ws.cell(row=r, column=2).value)
        if v and "テスト項目ID" in v:
            header_row = r
            break
    if header_row is None:
        return []

    result_groups: List[Tuple[int, int]] = []
    for c in range(1, (ws.max_column or 0) + 1):
        v = _cell_str(ws.cell(row=header_row, column=c).value)
        if v and "検査結果" in v and "Result" in v:
            check_col = c
            remark_col = c + 1
            for mr in ws.merged_cells.ranges:
                if mr.min_row == header_row and mr.min_col == c:
                    if mr.max_col > c:
                        remark_col = mr.max_col
                    break
            result_groups.append((check_col, remark_col))
    if not result_groups:
        return []

    data_start = header_row + 1
    for mr in ws.merged_cells.ranges:
        if mr.min_row == header_row or (mr.min_row < header_row <= mr.max_row):
            data_start = max(data_start, mr.max_row + 1)

    col_purpose = _find_header_col(ws, header_row, "テスト目的")
    col_requirement = _find_header_col(ws, header_row, "テスト要件")
    col_procedure = _find_header_col(ws, header_row, "テスト手順")
    col_expected = _find_header_col(ws, header_row, "（期待）出力") or _find_header_col(ws, header_row, "期待）出力")
    col_models = _find_header_col(ws, header_row, "対象モデル")

    model_names: List[str] = []
    model_cols: List[int] = []
    if col_models:
        model_merge = None
        for mr in ws.merged_cells.ranges:
            if mr.min_row <= header_row <= mr.max_row and mr.min_col <= col_models <= mr.max_col:
                model_merge = mr
                break
        if model_merge:
            name_row = model_merge.max_row + 1
            for c in range(model_merge.min_col, model_merge.max_col + 1):
                name = _cell_str(ws.cell(row=name_row, column=c).value)
                if name:
                    model_names.append(name)
                    model_cols.append(c)

    sheet_cases: List[SWITestCase] = []
    for r in range(data_start, (ws.max_row or 0) + 1):
        b_val = _cell_str(ws.cell(row=r, column=2).value)
        if not b_val:
            continue
        case_id, swi_id = _parse_case_id(b_val)
        if not case_id:
            continue

        applicable_models = []
        for name, c in zip(model_names, model_cols):
            mark = _cell_str(ws.cell(row=r, column=c).value)
            if mark in ("〇", "○", "〇〇", "o", "O"):
                applicable_models.append(name)

        remarks: List[SWICaseRemark] = []
        for gi, (check_col, remark_col) in enumerate(result_groups, start=1):
            check = _cell_str(ws.cell(row=r, column=check_col).value)
            remark = _cell_str(ws.cell(row=r, column=remark_col).value)
            if check or remark:
                remarks.append(SWICaseRemark(group_index=gi, check=check, remark=remark))

        if not any(rm.remark for rm in remarks):
            continue
        checks = [rm.check for rm in remarks if rm.check]
        if checks and all("対象外" in c for c in checks):
            continue

        sheet_cases.append(
            SWITestCase(
                sheet_name=ws.title.strip(),
                row=r,
                case_id=case_id,
                swi_id=swi_id,
                purpose=_truncate(_cell_str(ws.cell(row=r, column=col_purpose).value) if col_purpose else ""),
                requirement=_truncate(_cell_str(ws.cell(row=r, column=col_requirement).value) if col_requirement else ""),
                procedure=_truncate(_cell_str(ws.cell(row=r, column=col_procedure).value) if col_procedure else ""),
                expected=_truncate(_cell_str(ws.cell(row=r, column=col_expected).value) if col_expected else ""),
                models=", ".join(applicable_models),
                remarks=remarks,
            )
        )
    return sheet_cases


def _find_header_col(ws, header_row: int, keyword: str) -> Optional[int]:
    for c in range(1, (ws.max_column or 0) + 1):
        v = _cell_str(ws.cell(row=header_row, column=c).value)
        if v and keyword in v:
            return c
    return None


def _parse_case_id(b_val: str) -> Tuple[str, str]:
    lines = [ln.strip() for ln in b_val.split("\n") if ln.strip()]
    case_id = ""
    swi_id = ""
    for ln in lines:
        m = re.match(r"\[([^\[\]]+)\]", ln)
        if m and not swi_id:
            swi_id = m.group(1)
            continue
        if not case_id:
            case_id = ln
    if not case_id and swi_id:
        m = re.search(r"(\d+(?:[-－_]\d+)+)\s*-V\d+\s*$", swi_id)
        if m:
            case_id = m.group(1).replace("－", "-").replace("_", "-")
    return case_id, swi_id


class SWILogFinder:
    """嵌套 zip/7z 日志检索器（完整保留 Shift-JIS 0x5C 路径修复与二回目优先机制）。"""

    def __init__(self, zip_path: str):
        self.zip_path = zip_path
        self.zf = None
        self.entries: List[Tuple[str, zipfile.ZipInfo]] = []
        try:
            self.zf = zipfile.ZipFile(zip_path, "r")
            for info in self.zf.infolist():
                self.entries.append((self._decode_name(info), info))
        except Exception as exc:
            logger.error("ログzip読み込み失敗 (%s): %s", zip_path, exc)

    def close(self) -> None:
        if self.zf:
            try:
                self.zf.close()
            except Exception:
                pass

    @staticmethod
    def _decode_name(info: zipfile.ZipInfo) -> str:
        name = info.filename
        if info.flag_bits & 0x800:
            return name
        try:
            return name.encode("cp437").decode("cp932")
        except (UnicodeEncodeError, UnicodeDecodeError):
            try:
                raw = name.encode("cp437")
            except UnicodeEncodeError:
                return name
            repaired = SWILogFinder._repair_sjis_backslash(raw)
            if repaired is None:
                return name
            try:
                return repaired.decode("cp932")
            except UnicodeDecodeError:
                return name

    @staticmethod
    def _repair_sjis_backslash(raw: bytes) -> Optional[bytes]:
        out = bytearray()
        i, n = 0, len(raw)
        repaired = False
        while i < n:
            b = raw[i]
            if 0x81 <= b <= 0x9F or 0xE0 <= b <= 0xFC:
                if i + 1 < n and raw[i + 1] == 0x2F:
                    out.append(b)
                    out.append(0x5C)
                    repaired = True
                    i += 2
                    continue
            out.append(b)
            i += 1
        return bytes(out) if repaired else None

    @staticmethod
    def _detect_model_folder(part: str) -> Optional[str]:
        p = _norm(part)
        if p in ("b", "n"):
            return part.strip()[0].upper()
        if p.startswith("bシリーズ") or p.startswith("nシリーズ"):
            return "B" if p[0] == "b" else "N"
        return None

    def find_case_log(
        self,
        case: SWITestCase,
    ) -> Tuple[List[Tuple[str, bytes]], List[Tuple[str, str]], str, List[str]]:
        if not self.entries or self.zf is None:
            return [], [], "", []

        sheet_keys = _sheet_keys(case.sheet_name)
        sheet_entries = [
            (name, info)
            for name, info in self.entries
            if any(k and k in _norm(name) for k in sheet_keys)
        ] or list(self.entries)

        candidates = self._collect_candidates(sheet_entries, case)
        if not candidates:
            return [], [], "", []

        prefer = case.prefer_models
        images: List[Tuple[str, bytes]] = []
        waves: List[Tuple[str, str]] = []
        desc_parts: List[str] = []
        missing_models: List[str] = []

        archive_or_dir = [c for c in candidates if c["type"] in ("archive", "dir")]
        direct_cands = [c for c in candidates if c["type"] in ("image", "wave")]

        if archive_or_dir:
            selected, missing_models = self._select_candidates_per_model(archive_or_dir, case)
            covered_models = set()
            for model, cand in selected:
                if cand is None:
                    continue
                try:
                    c_images, c_waves = self._extract_log_content(cand, model, case.sheet_name)
                except Exception:
                    continue
                images.extend(c_images)
                waves.extend(c_waves)
                desc_parts.append(cand["name"])
                if c_images or c_waves:
                    if model:
                        covered_models.add(model)
                    elif cand.get("model"):
                        covered_models.add(cand["model"])
            extra_direct = [c for c in direct_cands if c["model"] and c["model"] not in covered_models]
            if extra_direct:
                d_images, d_waves = self._collect_direct_logs(extra_direct, case)
                images.extend(d_images)
                waves.extend(d_waves)
                covered_models.update(c["model"] for c in extra_direct)
                desc_parts.append(", ".join(c["name"] for c in extra_direct[:MAX_IMAGES_PER_CASE]))
            missing_models = [m for m in missing_models if m not in covered_models]
        else:
            if not direct_cands:
                return [], [], "", []
            images, waves = self._collect_direct_logs(direct_cands, case)
            desc_parts.append(", ".join(c["name"] for c in direct_cands[:MAX_IMAGES_PER_CASE]))
            if len(prefer) >= 2:
                models_found = {c["model"] for c in direct_cands if c["model"]}
                if models_found and not models_found >= prefer:
                    missing_models = sorted(prefer - models_found)

        max_images = MAX_IMAGES_PER_CASE * (2 if len(prefer) >= 2 else 1)
        images = images[:max_images]
        waves = waves[:MAX_WAVES_PER_CASE]
        if not images and not waves:
            return [], [], "", missing_models
        return images, waves, ", ".join(desc_parts), missing_models

    def _collect_candidates(self, sheet_entries, case: SWITestCase) -> List[Dict]:
        case_key = _strip_markers(_norm(case.case_id))
        swi_key = _strip_markers(_norm(case.swi_id)) if case.swi_id else ""
        mentioned = [_norm(n) for n in case.mentioned_log_names]
        mentioned_variants = list(mentioned)
        for mn in mentioned:
            m = re.match(r"^no(\d+)$", mn)
            if m:
                mentioned_variants.append(m.group(1))

        candidates: List[Dict] = []
        seen = set()
        for name, info in sheet_entries:
            if name in seen:
                continue
            rel = self._relative_parts(name, case.sheet_name)
            if not rel or (len(rel) > 5 and not name.endswith("/")):
                continue
            model = None
            parts = list(rel)
            detected = self._detect_model_folder(parts[0])
            if detected:
                model = detected
                parts = parts[1:]
            base = parts[-1] if parts else ""
            if not base:
                continue
            is_dir = name.endswith("/") or (info.is_dir() if hasattr(info, "is_dir") else False)
            ext = os.path.splitext(base)[1].lower()
            is_archive = ext in ARCHIVE_EXTS and not is_dir
            is_image = ext in IMAGE_EXTS and not is_dir
            is_wave = ext in WAVE_EXTS and not is_dir

            norm_full = _norm(base)
            stem = os.path.splitext(base)[0] if (is_archive or is_image or is_wave) else base
            cand_key = _strip_markers(_norm(stem))

            matched = (
                (case_key and cand_key == case_key)
                or (swi_key and cand_key == swi_key)
                or (is_dir and case_key and (case_key == cand_key or cand_key.endswith("-" + case_key)))
                or any(mv and (mv == cand_key or mv == norm_full) for mv in mentioned_variants)
            )
            if not matched:
                continue
            if is_archive and ext == ".7z" and not HAS_PY7ZR:
                continue

            path_norm = _norm(name)
            entry_type = "archive" if is_archive else ("image" if is_image else ("wave" if is_wave else "dir"))
            candidates.append(
                {
                    "name": name,
                    "base": base,
                    "type": entry_type,
                    "ext": ext,
                    "model": model,
                    "has_2nd": bool(re.search(r"(二回目|2回目)", path_norm)),
                    "has_date": bool(re.search(r"[-_]0[89]\d{2}(?:\.[a-z0-9]+)?$", path_norm)),
                    "mentioned_match": any(
                        mn and (mn in norm_full or norm_full in mn or mn in cand_key or cand_key in mn)
                        for mn in mentioned
                    ),
                    "info": info,
                }
            )
            seen.add(name)
        return candidates

    def _relative_parts(self, entry_name: str, sheet_name: str) -> Optional[List[str]]:
        keys = _sheet_keys(sheet_name)
        parts = [p for p in entry_name.split("/") if p]
        for i, p in enumerate(parts):
            np = _norm(p)
            if any(key and (key in np or np in key) for key in keys):
                return parts[i + 1 :]
        if len(parts) > 1 and not self._detect_model_folder(parts[0]):
            return parts[1:]
        return parts

    def _select_candidate(self, candidates: List[Dict], case: SWITestCase) -> Optional[Dict]:
        if not candidates:
            return None
        prefer_models = case.prefer_models

        def score(c):
            s = 0
            if c["mentioned_match"]:
                s += 100
            if c["has_2nd"]:
                s += 50
            if c.get("has_date"):
                s += 30
            if not prefer_models or c["model"] is None or c["model"] in prefer_models:
                s += 10
            return s

        return sorted(candidates, key=lambda c: (-score(c), 0 if c["model"] == "B" else 1, len(c["name"])))[0]

    def _select_candidates_per_model(self, candidates: List[Dict], case: SWITestCase):
        prefer = case.prefer_models
        if len(prefer) < 2:
            return [(None, self._select_candidate(candidates, case))], []
        selected, missing = [], []
        for m in sorted(prefer):
            mcands = [c for c in candidates if c["model"] == m]
            if mcands:
                selected.append((m, self._select_candidate(mcands, case)))
            else:
                missing.append(m)
        if not selected:
            return [(None, self._select_candidate(candidates, case))], []
        return selected, missing

    def _collect_direct_logs(self, direct_cands: List[Dict], case: SWITestCase):
        prefer = case.prefer_models
        chosen = direct_cands
        if prefer:
            pref = [c for c in direct_cands if c["model"] in prefer]
            if pref:
                chosen = pref
        chosen = sorted(chosen, key=lambda c: ({"B": 0, "N": 1}.get(c["model"], 2), c["name"]))
        images, waves = [], []
        for m in ("B", "N", None):
            grp = [c for c in chosen if c["model"] == m]
            if not grp:
                continue
            g_imgs, g_waves = [], []
            for c in grp:
                try:
                    data = self.zf.read(c["info"])
                except Exception:
                    continue
                if c["type"] == "wave":
                    g_waves.append((c["name"], data))
                else:
                    g_imgs.append((c["name"], data))
            if g_waves:
                waves.extend(self._select_waves(g_waves))
            else:
                images.extend(self._prefer_2nd_images(g_imgs))
        return images, waves

    def _extract_log_content(self, cand: Dict, model: Optional[str], sheet_name: str):
        if cand["type"] == "archive":
            data = self.zf.read(cand["info"])
            images, waves = self._logs_from_archive_bytes(data, cand["ext"], model)
        else:
            images, waves = self._logs_from_dir(cand["name"], sheet_name)
        return ([], waves) if waves else (images, [])

    def _logs_from_archive_bytes(self, data: bytes, ext: str, model: Optional[str]):
        images, waves = [], []
        if data[:4] in (b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08"):
            ext = ".zip"
        elif data[:6] == b"7z\xbc\xaf'\x1c":
            ext = ".7z"
        if ext == ".zip":
            with zipfile.ZipFile(io.BytesIO(data)) as nested:
                for info in nested.infolist():
                    name = self._decode_name(info)
                    if name.endswith("/"):
                        continue
                    e_ext = os.path.splitext(name)[1].lower()
                    disp = f"{model}/{name}" if model else name
                    if e_ext in IMAGE_EXTS:
                        images.append((disp, nested.read(info)))
                    elif e_ext in WAVE_EXTS:
                        waves.append((disp, nested.read(info)))
        elif ext == ".7z" and HAS_PY7ZR:
            import py7zr

            with tempfile.TemporaryDirectory(prefix="swi_7z_") as td:
                with py7zr.SevenZipFile(io.BytesIO(data)) as z7:
                    z7.extractall(td)
                for root, _, files in os.walk(td):
                    for fn in sorted(files):
                        e_ext = os.path.splitext(fn)[1].lower()
                        if e_ext not in IMAGE_EXTS and e_ext not in WAVE_EXTS:
                            continue
                        rel = os.path.relpath(os.path.join(root, fn), td).replace("\\", "/")
                        disp = f"{model}/{rel}" if model else rel
                        with open(os.path.join(root, fn), "rb") as fh:
                            if e_ext in IMAGE_EXTS:
                                images.append((disp, fh.read()))
                            else:
                                waves.append((disp, fh.read()))
        return self._prefer_2nd_images(images), self._select_waves(waves)

    def _logs_from_dir(self, dir_name: str, sheet_name: str):
        prefix = dir_name.rstrip("/") + "/"
        images, waves = [], []
        for name, info in self.entries:
            if name == dir_name or not name.startswith(prefix) or name.endswith("/"):
                continue
            e_ext = os.path.splitext(name)[1].lower()
            rel = self._relative_parts(name, sheet_name)
            disp = "/".join(rel) if rel else name
            if e_ext in IMAGE_EXTS:
                images.append((disp, self.zf.read(info)))
            elif e_ext in WAVE_EXTS:
                waves.append((disp, self.zf.read(info)))
        return self._prefer_2nd_images(images), self._select_waves(waves)

    @staticmethod
    def _select_waves(waves: List[Tuple[str, bytes]]) -> List[Tuple[str, str]]:
        if not waves:
            return []
        second = [(n, b) for n, b in waves if re.search(r"(二回目|2回目)", _norm(n))]
        if second:
            waves = second
        non_bracket = [(n, b) for n, b in waves if not os.path.basename(n).startswith("[")]
        if non_bracket:
            waves = non_bracket
        waves = waves[:MAX_WAVES_PER_MODEL]
        return [(disp, _wgd7_to_prompt_text(data)) for disp, data in waves]

    @staticmethod
    def _prefer_2nd_images(images: List[Tuple[str, bytes]]) -> List[Tuple[str, bytes]]:
        if not images:
            return []
        second = [(n, b) for n, b in images if re.search(r"(二回目|2回目)", _norm(n))]
        return second if second else images


def _wgd7_to_prompt_text(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp932", "utf-8"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            text = data.decode("utf-8", errors="replace")
    lines = text.splitlines()
    data_idx = [i for i, ln in enumerate(lines) if ln.startswith("WAVE GRAPH DATA")]
    if not data_idx:
        return _truncate(text, 30000)
    first, last = data_idx[0], data_idx[-1]
    header = lines[:first]
    data_lines = lines[first : last + 1]
    tail = lines[last + 1 :][-5:]
    n = len(data_lines)
    if n <= MAX_WGD7_DATA_LINES:
        kept = data_lines
        note = ""
    else:
        step = -(-n // MAX_WGD7_DATA_LINES)
        kept = data_lines[::step]
        if kept[-1] != data_lines[-1]:
            kept.append(data_lines[-1])
        note = f"# ※ サンプリングデータは全{n}行のうち{step}行おきに間引き表示"
    parts = ["\n".join(header)]
    if note:
        parts.append(note)
    parts.append("\n".join(kept))
    if tail:
        parts.append("\n".join(tail))
    return "\n".join(parts)


def build_swi_chunks(
    cases: List[SWITestCase],
    filename: str,
    log_finder: Optional[SWILogFinder],
) -> Tuple[List[ParsedChunk], List[PointOutItem]]:
    chunks: List[ParsedChunk] = []
    auto_points: List[PointOutItem] = []

    for case in cases:
        images: List[Tuple[str, bytes]] = []
        waves: List[Tuple[str, str]] = []
        log_desc = ""
        missing_models: List[str] = []
        if case.log_mentioned and log_finder is not None:
            try:
                images, waves, log_desc, missing_models = log_finder.find_case_log(case)
            except Exception as exc:
                logger.error("ケース %s ログ検索失敗: %s", case.case_id, exc)

        if case.log_mentioned and log_finder is not None and missing_models and (images or waves):
            for m in missing_models:
                others = sorted(case.prefer_models - {m})
                auto_points.append(
                    PointOutItem(
                        id=str(uuid.uuid4()),
                        category=SWI_SKILL_CAUSE_CATEGORY,
                        severity="中",
                        location=f"{case.sheet_name} {case.case_id}（行{case.row}）",
                        description=(
                            f"CheckにOK({','.join(sorted(case.prefer_models))})と複数機種の実施記載が"
                            f"ありますが、{m}機種のログがログzip内に見つかりません"
                            f"（{'・'.join(others)}機種のログは検出済み）。"
                        ),
                        suggestion=f"{m}機種のログを確認し、ログzipに追加してください。",
                        status=ReviewStatus.pending,
                        pass_stage="hard_rule",
                        sheet_name=case.sheet_name,
                    )
                )

        if case.log_mentioned and not images and not waves:
            desc = (
                "備考にログの取得が記載されていますが、ログzipがアップロードされていません。"
                if log_finder is None
                else f"備考にログの取得が記載されていますが、ログzip内に該当ケース（{case.case_id}）のログが見つかりません。"
            )
            auto_points.append(
                PointOutItem(
                    id=str(uuid.uuid4()),
                    category=SWI_SKILL_CAUSE_CATEGORY,
                    severity="中",
                    location=f"{case.sheet_name} {case.case_id}（行{case.row}）",
                    description=desc,
                    suggestion="該当テストケースのログを確認し、ログzipに追加してください。",
                    status=ReviewStatus.pending,
                    pass_stage="hard_rule",
                    sheet_name=case.sheet_name,
                )
            )

        text = _build_case_text(case, filename, images, waves, log_desc)
        chunks.append(
            ParsedChunk(
                chunk_id=f"{filename}_{case.sheet_name}_{case.case_id}_r{case.row}",
                label=f"{filename} - {case.sheet_name} - {case.case_id}",
                source_file=filename,
                sheet_name=case.sheet_name,
                stage=DocumentStage.swi,
                layout_type=BlockLayoutType.condition_action_table,
                text_content=text,
                excel_row_start=case.row,
                excel_row_end=case.row,
                images=images,
                prompt_kind="swi",
                swi_location=f"{case.sheet_name} {case.case_id}（行{case.row}）",
            )
        )
    return chunks, auto_points


def _build_case_text(
    case: SWITestCase,
    filename: str,
    images: List[Tuple[str, bytes]],
    waves: List[Tuple[str, str]],
    log_desc: str,
) -> str:
    lines = [
        f"【ファイル名】: {filename}",
        f"【シート名】: {case.sheet_name}",
        f"【テストケース】: {case.case_id}{f' [{case.swi_id}]' if case.swi_id else ''}（Excel行{case.row}）",
    ]
    if case.purpose:
        lines.append(f"【テスト目的】:\n{case.purpose}")
    if case.requirement:
        lines.append(f"【テスト要件】:\n{case.requirement}")
    if case.procedure:
        lines.append(f"【テスト手順】:\n{case.procedure}")
    if case.expected:
        lines.append(f"【（期待）出力、許容誤差】:\n{case.expected}")
    if case.models:
        lines.append(f"【対象モデル】: {case.models}")
    for rm in case.remarks:
        if rm.check or rm.remark:
            lines.append(f"【検査結果{rm.group_index} Check】: {rm.check}")
            if rm.remark:
                lines.append(f"【検査結果{rm.group_index} 備考Remarks】:\n{_truncate(rm.remark, 2000)}")
    if case.log_mentioned:
        if waves:
            w_names = ", ".join(n for n, _ in waves)
            lines.append(f"【ログ】: {log_desc} → 波形ファイル（wgd7）{len(waves)}件を添付: {w_names}")
            for i, (w_name, w_text) in enumerate(waves, start=1):
                lines.append(f"【波形ログ{i}: {w_name}】")
                lines.append(w_text)
        elif images:
            img_names = ", ".join(n.split("/")[-1] for n, _ in images)
            lines.append(f"【ログ】: {log_desc} → 画像 {len(images)}枚を添付: {img_names}")
        else:
            lines.append("【ログ】: 備考にログの記載がありますが、ログzip内に対応するログが見つかりませんでした")
    else:
        lines.append("【ログ】: このケースにはログの記載はありません（備考記載内容のみでレビュー）")
    return "\n".join(lines)


def is_swi_file(filename: str) -> bool:
    base = os.path.splitext(os.path.basename(filename or ""))[0]
    return "swi" in base.lower() or "ソフトウェア結合テスト" in base
