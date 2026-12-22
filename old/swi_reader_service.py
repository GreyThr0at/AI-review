# SWI 成绩书专用审查服务（约1233行）：

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWI帳票レビュー用サービス：
1. SWI成績書Excelからテストケース（テスト項目sheetの検査結果・備考）を抽出する
2. ログzipからケースに対応するログ画像を検索・抽出する（後端コード方式）

SWI帳票の構造（例）:
- sheet名に「テスト項目」を含むsheetがレビュー対象
- ヘッダー行（例: 行10）に「テスト項目ID」「検査結果 Result」（複数列可、2列マージ）等がある
- 各「検査結果 Result」は2列のマージセルで、下位行（例: 行14）で「Check」と「備考 Remarks」に分かれる
- 備考Remarksに記載がある行がテスト実施済みケース（記載なし=未実施）
- 備考に「ログ」「Log」「log」が含まれる場合はログファイルが残っている
  → ログzip内の該当ケースの画像をAIに添付してレビューする
- ログzip内で「二回目」「2回目」のログが存在する場合はそれを優先する
- 備考に「（期待）出力、許容誤差」のコピーがあるだけのケースは問題ではない
"""

import os
import io
import re
import uuid
import zipfile
import logging
import unicodedata
from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional

import openpyxl

from config import UPLOAD_DIR
from models import PointOutItem, ReviewStatus
from excel_reader_service import ExcelChunk

logger = logging.getLogger(__name__)

# ================= 定数 =================
# SWIスキルのcause_category（SWIレビューで使用するskill）
SWI_SKILL_CAUSE_CATEGORY = "テスト結果報告の不備・Inadequate Test Result Report"

# 備考内のログキーワード
LOG_KEYWORDS = ("ログ", "Log", "log", "エビデンス")

# ログ画像として扱う拡張子
IMAGE_EXTS = ('.png', '.jpg', '.jpeg', '.bmp', '.gif')

# 波形ファイル（PANATERM波形ログ）として扱う拡張子
# （.wgd7 が正式拡張子。表記揺れの .wdj7 も許容）
WAVE_EXTS = ('.wgd7', '.wdj7')

# 1ケースあたりの最大添付画像数（トークン制限保護）
MAX_IMAGES_PER_CASE = 4

# 1機種あたりの最大添付波形ファイル数
MAX_WAVES_PER_MODEL = 2

# 1ケースあたりの最大添付波形ファイル数（トークン制限保護）
MAX_WAVES_PER_CASE = 3

# 波形ファイルのプロンプト内サンプリングデータ行数上限（超過分は間引き表示）
MAX_WGD7_DATA_LINES = 500

# ログアーカイブ拡張子
ARCHIVE_EXTS = ('.zip', '.7z')

# py7zrが利用可能か（7zログ対応。無い場合はzipのみ対応）
try:
    import py7zr  # noqa: F401
    HAS_PY7ZR = True
except ImportError:
    HAS_PY7ZR = False


# ================= データモデル =================

@dataclass
class SWICaseRemark:
    """1つの検査結果列組のCheck/備考"""
    group_index: int      # 検査結果列の番号（1始まり）
    check: str            # Check値（例: OK(B)）
    remark: str           # 備考Remarksの内容


@dataclass
class SWITestCase:
    """SWI成績書の1テストケース（Excelの1行）"""
    sheet_name: str                     # sheet名（トリム前）
    row: int                            # Excel上の行番号
    case_id: str                        # テスト項目ID（例: 10-7）
    swi_id: str                         # SWI ID（例: SWI-CMC-RET-R-10-7-V1）
    purpose: str = ""                   # テスト目的
    requirement: str = ""               # テスト要件
    procedure: str = ""                 # テスト手順
    expected: str = ""                  # （期待）出力、許容誤差
    models: str = ""                    # 対象モデル（例: A7B, A7N）
    remarks: List[SWICaseRemark] = field(default_factory=list)

    @property
    def log_mentioned(self) -> bool:
        """備考のどこかにログの記載があるか
        （「ログ/Log/log」キーワード、または .zip/.7z/.wgd7 等の
         ログファイル名の直接言及）
        """
        for r in self.remarks:
            for kw in LOG_KEYWORDS:
                if kw in r.remark:
                    return True
            if re.search(r'\.(?:zip|7z|rar|wgd7|wdj7)(?![0-9a-z])', r.remark, re.IGNORECASE):
                return True
        return False

    @property
    def mentioned_log_names(self) -> List[str]:
        """備考から抽出したログファイル名（例: 10-7.zip, 10-3_2回目）"""
        names = []
        for r in self.remarks:
            names.extend(_extract_log_names(r.remark))
        return names

    @property
    def prefer_models(self) -> set:
        """Check値の(B)/(N)表記から優先機種フォルダを取得"""
        models = set()
        for r in self.remarks:
            for m in re.findall(r'[（(]\s*([BNbn])\s*[)）]', r.check):
                models.add(m.upper())
        return models


# ================= 共通ユーティリティ =================

def _norm(s: str) -> str:
    """比較用正規化: NFKC（全角→半角等）＋空白・引用符除去＋小文字化"""
    if s is None:
        return ""
    s = unicodedata.normalize('NFKC', str(s))
    s = s.replace('－', '-').replace('―', '-').replace('−', '-')
    s = re.sub(r"[\s'\"`]+", '', s)
    return s.lower()


# 末尾マーカー（二回目/2回目/0901等）を除去するパターン
_MARKER_TAIL_RE = re.compile(
    r'[-_]*(?:二回目|2回目|三回目|3回目|四回目|4回目|五回目|5回目|六回目|6回目|0[89]\d{2})$'
)

# 末尾のバージョン接尾辞（-V1/-V2等）を除去するパターン
# （ExcelのSWI IDがV2でもログフォルダがV1のケースに対応するため比較時はバージョン無視）
_VERSION_TAIL_RE = re.compile(r'[-_]+v\d+$')


def _strip_markers(s: str) -> str:
    """ケース識別名から末尾の回次・日付・バージョン・機種マーカーを除去する"""
    prev = None
    while prev != s:
        prev = s
        m = _MARKER_TAIL_RE.search(s)
        if m and m.end() == len(s):
            s = s[:m.start()]
            continue
        m = _VERSION_TAIL_RE.search(s)
        if m and m.end() == len(s):
            s = s[:m.start()]
            continue
        m = re.search(r'[-_]+[BNbn]$', s)
        if m:
            s = s[:m.start()]
    return s


def _sheet_keys(sheet_name: Optional[str]) -> List[str]:
    """
    sheet名からログフォルダ照合用のキー一覧を作成する
    - sheet名全体（正規化済み）
    - 括弧内の核心名（例: 「5.テスト項目Test item(パルス再生)」→「パルス再生」）
      ※ ログzipのトップフォルダが「パルス再生機能」等、括弧名を含む名前の場合に一致させる
    """
    keys: List[str] = []
    ns = _norm(sheet_name)
    if ns:
        keys.append(ns)
    for m in re.finditer(r'[（(]([^（）()]+)[）)]', sheet_name or ''):
        k = _norm(m.group(1))
        if k and k not in keys:
            keys.append(k)
    return keys


def _cell_str(v) -> str:
    """セル値を文字列化（None→空文字）"""
    if v is None:
        return ""
    return str(v).strip()


def _extract_log_names(text: str) -> List[str]:
    """
    備考テキストからログファイル名らしきトークンを抽出する
    例: 「ログ:\n10-7.zip」「10-3_2回目」「ログ:10-9.zip」
    """
    if not text:
        return []
    names = []
    # 拡張子付き（zip/7z）
    for m in re.finditer(r'[0-9A-Za-z_\-．.\uFF0D]+\.(?:zip|7z|rar)', text, re.IGNORECASE):
        tok = m.group(0)
        if tok not in names:
            names.append(tok)
    # ログ/Log/log/エビデンスマーカーの直後のトークン（拡張子なしの場合）
    for m in re.finditer(r'(?:ログ|[Ll]og|エビデンス)\s*[:：]?\s*\n?\s*([0-9A-Za-z_\-．.\uFF0D]+)', text):
        tok = m.group(1).rstrip('：:、。')
        if tok and _norm(tok) not in (_norm(n) for n in names):
            if tok not in names:
                names.append(tok)
    return names


def _truncate(text: str, limit: int = 1500) -> str:
    """長いセル内容をプロンプト用に切り詰める"""
    if not text:
        return ""
    if len(text) <= limit:
        return text
    return text[:limit] + "\n…（以下省略）"


# ================= SWI成績書Excel解析 =================

def read_swi_test_cases(file_path: str, filename: str,
                        selected_sheets: List[str] = None) -> List[SWITestCase]:
    """
    SWI成績書Excelからテストケース一覧を読み込む

    - sheet名に「テスト項目」を含む表示シートを対象とする
      （selected_sheets指定時はその中から選択されたシートのみ）
    - ヘッダー行（B列にテスト項目IDがある行）を特定し、
      「検査結果 Result」のマージセル列（複数可）を検出する
    - 各検査結果列組のCheck/備考Remarksをデータ行から収集する
    - 備考に記載がある行のみテストケースとして返す
    """
    cases: List[SWITestCase] = []
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        for ws in wb.worksheets:
            if ws.sheet_state != 'visible':
                continue
            if 'テスト項目' not in ws.title:
                continue
            if selected_sheets is not None and ws.title not in selected_sheets:
                logger.info(f"SWI sheet '{ws.title}': 選択対象外のためスキップ")
                continue
            try:
                sheet_cases = _read_sheet_cases(ws)
                cases.extend(sheet_cases)
                logger.info(f"SWI sheet '{ws.title}': {len(sheet_cases)} テストケースを抽出")
            except Exception as e:
                logger.error(f"SWI sheet '{ws.title}' の解析に失敗: {e}")
    finally:
        wb.close()
    logger.info(f"SWIファイル {filename}: 全 {len(cases)} テストケース（備考記載あり）")
    return cases


def list_swi_sheets_from_bytes(data: bytes) -> List[str]:
    """SWI成績書のバイト列からレビュー対象シート（テスト項目）名一覧を返す"""
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        sheets = []
        for ws in wb.worksheets:
            if ws.sheet_state != 'visible' or 'テスト項目' not in ws.title:
                continue
            # 実際にテスト項目IDヘッダーを持つシートのみ対象にする
            # （「4.テスト項目概要」「(備考)…テスト項目作成手順」等を除外）
            has_header = False
            for row in ws.iter_rows(min_row=1, max_row=30, min_col=2, max_col=2,
                                    values_only=True):
                v = row[0]
                if v and 'テスト項目ID' in str(v):
                    has_header = True
                    break
            if has_header:
                sheets.append(ws.title)
        return sheets
    finally:
        wb.close()


def _read_sheet_cases(ws) -> List[SWITestCase]:
    """1シート分のテストケース抽出"""
    # 1. ヘッダー行を検索（B列=列2に「テスト項目ID」を含む行、上から30行まで）
    header_row = None
    for r in range(1, 31):
        v = _cell_str(ws.cell(row=r, column=2).value)
        if v and 'テスト項目ID' in v:
            header_row = r
            break
    if header_row is None:
        logger.warning(f"sheet '{ws.title}': テスト項目IDのヘッダー行が見つかりません")
        return []

    # 2. 検査結果列組を検出（ヘッダー行で「検査結果」+「Result」を含むセル）
    #    マージ範囲から (check_col, remark_col) を決定する
    result_groups: List[Tuple[int, int]] = []
    for c in range(1, ws.max_column + 1):
        v = _cell_str(ws.cell(row=header_row, column=c).value)
        if v and '検査結果' in v and 'Result' in v:
            check_col = c
            remark_col = c + 1
            # マージセル（例 U10:V10）なら右端を備考列とする
            for mr in ws.merged_cells.ranges:
                if mr.min_row == header_row and mr.min_col == c:
                    if mr.max_col > c:
                        remark_col = mr.max_col
                    break
            result_groups.append((check_col, remark_col))
    if not result_groups:
        logger.warning(f"sheet '{ws.title}': 検査結果 Result 列が見つかりません")
        return []

    # 3. データ開始行: ヘッダー行のマージ（縦方向含む）の最終行 + 1
    data_start = header_row + 1
    for mr in ws.merged_cells.ranges:
        if mr.min_row == header_row or (mr.min_row < header_row <= mr.max_row):
            data_start = max(data_start, mr.max_row + 1)

    # 4. 各列の意味を特定（テスト目的/要件/手順/期待出力/対象モデル）
    col_purpose = _find_header_col(ws, header_row, 'テスト目的')
    col_requirement = _find_header_col(ws, header_row, 'テスト要件')
    col_procedure = _find_header_col(ws, header_row, 'テスト手順')
    col_expected = _find_header_col(ws, header_row, '（期待）出力')
    if not col_expected:
        col_expected = _find_header_col(ws, header_row, '期待）出力')
    col_models = _find_header_col(ws, header_row, '対象モデル')

    # 5. 対象モデル列のヘッダー（マージF10:L11等）の下の機種名行（例: A7B, C7B, ...）
    model_names: List[str] = []
    model_cols: List[int] = []
    if col_models:
        # 対象モデルのマージ範囲を取得（縦に結合されている想定 F10:L11 等）
        model_merge = None
        for mr in ws.merged_cells.ranges:
            if mr.min_row <= header_row <= mr.max_row and mr.min_col <= col_models <= mr.max_col:
                model_merge = mr
                break
        if model_merge:
            # マージ範囲直下の行（例: 行12）に機種名が並ぶ
            name_row = model_merge.max_row + 1
            for c in range(model_merge.min_col, model_merge.max_col + 1):
                name = _cell_str(ws.cell(row=name_row, column=c).value)
                if name:
                    model_names.append(name)
                    model_cols.append(c)

    # 6. データ行を走査
    sheet_cases: List[SWITestCase] = []
    for r in range(data_start, ws.max_row + 1):
        b_val = _cell_str(ws.cell(row=r, column=2).value)
        if not b_val:
            continue
        case_id, swi_id = _parse_case_id(b_val)
        if not case_id:
            continue

        # 対象モデル（〇/○が付いている機種）
        applicable_models = []
        for name, c in zip(model_names, model_cols):
            mark = _cell_str(ws.cell(row=r, column=c).value)
            if mark in ('〇', '○', '〇〇', 'o', 'O'):
                applicable_models.append(name)

        # 各検査結果列組のCheck/備考を収集
        remarks: List[SWICaseRemark] = []
        for gi, (check_col, remark_col) in enumerate(result_groups, start=1):
            check = _cell_str(ws.cell(row=r, column=check_col).value)
            remark = _cell_str(ws.cell(row=r, column=remark_col).value)
            if check or remark:
                remarks.append(SWICaseRemark(group_index=gi, check=check, remark=remark))

        # 備考に記載がある行のみテスト実施済みとする
        if not any(rm.remark for rm in remarks):
            continue
        # ただし全ての検査結果Checkが「対象外」の行は未実施として除外する
        checks = [rm.check for rm in remarks if rm.check]
        if checks and all('対象外' in c for c in checks):
            continue

        sheet_cases.append(SWITestCase(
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
        ))
    return sheet_cases


def _find_header_col(ws, header_row: int, keyword: str) -> Optional[int]:
    """ヘッダー行でkeywordを含む列を探す（マージセルの左上セル）"""
    for c in range(1, ws.max_column + 1):
        v = _cell_str(ws.cell(row=header_row, column=c).value)
        if v and keyword in v:
            return c
    return None


def _parse_case_id(b_val: str) -> Tuple[str, str]:
    """
    B列の値からケースIDとSWI IDを抽出する
    例: "10-1\n[SWI-CMC-RET-R-10-1-V1]" → ("10-1", "SWI-CMC-RET-R-10-1-V1")
    B列にSWI IDのみの記載の場合（例: "[SWI-CMC-CSV-R-14-13-V1]"）は
    SWI ID末尾の番号（例: "14-13"）をケースIDとして使用する
    """
    lines = [ln.strip() for ln in b_val.split('\n') if ln.strip()]
    case_id = ""
    swi_id = ""
    for ln in lines:
        m = re.match(r'\[([^\[\]]+)\]', ln)
        if m and not swi_id:
            swi_id = m.group(1)
            continue
        if not case_id:
            case_id = ln
    if not case_id and swi_id:
        m = re.search(r'(\d+(?:[-－_]\d+)+)\s*-V\d+\s*$', swi_id)
        if m:
            case_id = m.group(1).replace('－', '-').replace('_', '-')
    return case_id, swi_id


# ================= ログzip検索・画像抽出 =================

class SWILogFinder:
    """
    ログzipからケースに対応するログ画像を検索する

    ログzipの構造（実際には多少の揺れがある）:
      ログ/5.テスト項目(xxx)/B/15-1.zip          … ネストzip（B/Nフォルダ＋ケースID.zip）
      ログ/5.テスト項目(xxx)/B/10-7_二回目.zip    … 二回目ログ（優先）
      ログ/5.テスト項目(xxx)/N/SWI-CMC-RET-R-12-5-V1_0901.zip … SWI ID＋日付
      ログ/5.テスト項目(xxx)/B/10－2/10-2.png     … 直接フォルダ（全角文字含む）
      ログ/5.テスト項目(xxx)/B/SWI-.../二回目/xxx.png … フォルダ内二回目
      ログ/5.テスト項目(状態遷移)/Bシリーズ/2-17.png … モデルフォルダ直下に画像ファイル
      ログ/5.テスト項目(状態遷移)/Nシリーズ/2-1.png  … （Bシリーズ/Nシリーズ表記のモデルフォルダ）
    """

    def __init__(self, zip_path: str):
        self.zip_path = zip_path
        self.zf = None
        # (decoded_name, ZipInfo) のリスト
        self.entries: List[Tuple[str, zipfile.ZipInfo]] = []
        try:
            self.zf = zipfile.ZipFile(zip_path, 'r')
            for info in self.zf.infolist():
                name = self._decode_name(info)
                self.entries.append((name, info))
            logger.info(f"ログzip読み込み: {zip_path}, エントリ数={len(self.entries)}")
        except Exception as e:
            logger.error(f"ログzipの読み込みに失敗: {zip_path}: {e}")

    def close(self):
        if self.zf:
            try:
                self.zf.close()
            except Exception:
                pass

    @staticmethod
    def _decode_name(info: zipfile.ZipInfo) -> str:
        """zipエントリ名をデコード（UTF-8フラグなし→cp932(SJIS)と仮定）"""
        name = info.filename
        if info.flag_bits & 0x800:
            return name
        try:
            return name.encode('cp437').decode('cp932')
        except (UnicodeEncodeError, UnicodeDecodeError):
            # SJIS第2バイトの 0x5C(\) が 0x2F(/) に劣化したケースを修復して再試行
            # （例:「機能」の「能」= 0x94 0x5C → 0x94 0x2F。zip作成時に
            #   パス区切りと誤認されて置換されることで文字化けする）
            try:
                raw = name.encode('cp437')
            except UnicodeEncodeError:
                return name
            repaired = SWILogFinder._repair_sjis_backslash(raw)
            if repaired is None:
                return name
            try:
                return repaired.decode('cp932')
            except UnicodeDecodeError:
                return name

    @staticmethod
    def _repair_sjis_backslash(raw: bytes) -> bytes:
        """
        SJISリードバイト（0x81-0x9F / 0xE0-0xFC）直後の 0x2F(/) を 0x5C(\\) に修復する

        「能」(0x945C)、「表」(0x955C)、「ソ」(0x835C) 等は第2バイトに 0x5C を持つため、
        zip作成ツールがこれをパス区切りと誤認して 0x2F に置換してしまうことがある。
        正規のパス区切り 0x2F はリードバイトの直後には現れない（前の文字が完結している
        ため）ので、この位置の 0x2F を 0x5C に戻す修復は誤変換しない。
        修復が必要ない場合は None を返す。
        """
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
            else:
                out.append(b)
                i += 1
        return bytes(out) if repaired else None

    # ---------- 公開API ----------

    def find_case_log(self, case: SWITestCase) -> Tuple[List[Tuple[str, bytes]], List[Tuple[str, str]], str, List[str]]:
        """
        ケースに対応するログ（画像/波形）を検索する

        - CheckにOK(B)・OK(N)など複数機種の記載がある場合（prefer_modelsに
          B/N両方を含む場合）は、各機種のログをそれぞれ抽出してAIに渡す
        - ログ（アーカイブ/フォルダ）内に波形ファイル（wgd7）がある場合は
          画像の代わりに波形データのテキストを返す（wgd7が波形本体のため）
        - アーカイブ/フォルダ候補が無い場合はモデルフォルダ直下の
          画像/波形ファイル候補を全件収集する

        Returns:
            (images, waves, selected_desc, missing_models)
            images: [(表示名, 画像bytes), ...]
            waves: [(表示名, 波形テキスト), ...]
            selected_desc: 選択したログの説明（例: "B/10-7_二回目.zip"）。未発見時 ""
            missing_models: Checkに記載があるのにログが見つからなかった機種（例: ["N"]）
        """
        if not self.entries:
            return [], [], "", []

        # sheet名のマッチングキー: sheet名全体 + 括弧内の核心名
        # 例: sheet「5.テスト項目Test item(パルス再生)」→ ログzipのトップフォルダ「パルス再生機能」
        #     はsheet名全体を含まないが、括弧名「パルス再生」を含むため一致させる
        sheet_keys = _sheet_keys(case.sheet_name)
        # このsheetのフォルダ配下のエントリを集める
        sheet_entries = []
        for name, info in self.entries:
            path_norm = _norm(name)
            if any(key and key in path_norm for key in sheet_keys):
                sheet_entries.append((name, info))
        if not sheet_entries:
            # sheet名に一致するフォルダがzip内に無い場合
            # （例: トップフォルダが「エビデンス」等の汎用名の場合）は、
            # 全エントリを候補にする（ケースID/SWI ID/言及名の厳密一致で選別される）
            sheet_entries = list(self.entries)
        if not sheet_entries:
            return [], [], "", []

        # ケースに一致する候補を収集する
        candidates = self._collect_candidates(sheet_entries, case)
        if not candidates:
            return [], [], "", []

        prefer = case.prefer_models
        images: List[Tuple[str, bytes]] = []
        waves: List[Tuple[str, str]] = []
        desc_parts: List[str] = []
        missing_models: List[str] = []

        archive_or_dir = [c for c in candidates if c['type'] in ('archive', 'dir')]
        direct_cands = [c for c in candidates if c['type'] in ('image', 'wave')]
        if archive_or_dir:
            # 機種ごとに最良候補を選び、各機種のログを抽出する
            selected, missing_models = self._select_candidates_per_model(archive_or_dir, case)
            covered_models = set()
            for model, cand in selected:
                try:
                    c_images, c_waves = self._extract_log_content(cand, model, case.sheet_name)
                except Exception as e:
                    logger.error(f"ログの抽出に失敗 ({cand['name']}): {e}")
                    continue
                images.extend(c_images)
                waves.extend(c_waves)
                desc_parts.append(cand['name'])
                # 実際にログを抽出できた機種のみ「検出済み」とする
                if c_images or c_waves:
                    if model:
                        covered_models.add(model)
                    elif cand.get('model'):
                        covered_models.add(cand['model'])

            # フォルダ/アーカイブが無く、モデルフォルダ直下に画像/波形のみ存在する機種を補完
            # （例: N機種は N/SWI-...-V1/ フォルダ、B機種は B/SWI-...-V1.png の直下画像）
            extra_direct = [
                c for c in direct_cands
                if c['model'] and c['model'] not in covered_models
            ]
            if extra_direct:
                d_images, d_waves = self._collect_direct_logs(extra_direct, case)
                images.extend(d_images)
                waves.extend(d_waves)
                covered_models.update(c['model'] for c in extra_direct)
                desc_parts.append(", ".join(
                    c['name'] for c in extra_direct[:MAX_IMAGES_PER_CASE]
                ))
                logger.info(f"ケース {case.case_id}: 直下ログで機種 "
                            f"{','.join(sorted(c['model'] for c in extra_direct))} を補完")
            # 直下ログで補完できた機種は未検出から除外する
            missing_models = [m for m in missing_models if m not in covered_models]
        else:
            # モデルフォルダ直下の画像/波形ファイル候補（例: Bシリーズ/2-17.png）を全件収集
            direct_cands = [c for c in candidates if c['type'] in ('image', 'wave')]
            if not direct_cands:
                return [], [], "", []
            images, waves = self._collect_direct_logs(direct_cands, case)
            desc_parts.append(", ".join(c['name'] for c in direct_cands[:MAX_IMAGES_PER_CASE]))
            # 直下候補でも機種フォルダ分けがある場合は片方の機種の欠落を検出する
            # （例: Bシリーズ/2-25.png が無く Nシリーズ/2-25.png のみ存在）
            if len(prefer) >= 2:
                models_found = {c['model'] for c in direct_cands if c['model']}
                if models_found and not models_found >= prefer:
                    missing_models = sorted(prefer - models_found)
                    logger.warning(f"ケース {case.case_id}: 直下ログで未検出機種 "
                                   f"{','.join(missing_models)}（検出済み: {','.join(sorted(models_found))}）")

        # 上限適用（B/N両機種の場合は機種分まで許容）
        max_images = MAX_IMAGES_PER_CASE * (2 if len(prefer) >= 2 else 1)
        if len(images) > max_images:
            logger.warning(f"ケース {case.case_id}: 画像が{len(images)}枚 →先頭{max_images}枚に制限")
            images = images[:max_images]
        if len(waves) > MAX_WAVES_PER_CASE:
            logger.warning(f"ケース {case.case_id}: 波形が{len(waves)}件 →先頭{MAX_WAVES_PER_CASE}件に制限")
            waves = waves[:MAX_WAVES_PER_CASE]

        if not images and not waves:
            return [], [], "", missing_models

        desc = ", ".join(desc_parts)
        logger.info(f"ケース {case.case_id} ({case.sheet_name}): ログ {desc} から"
                    f"画像{len(images)}枚・波形{len(waves)}件を抽出"
                    + (f"（未検出機種: {','.join(missing_models)}）" if missing_models else ""))
        return images, waves, desc, missing_models

    # ---------- 内部処理 ----------

    @staticmethod
    def _detect_model_folder(part: str) -> Optional[str]:
        """
        フォルダ名からモデル（B/N）を判定する
        対応: "B", "N", "Bシリーズ", "Nシリーズ" 等
        """
        p = _norm(part)
        if p in ('b', 'n'):
            return part.strip()[0].upper()
        if p.startswith('bシリーズ') or p.startswith('nシリーズ'):
            return 'B' if p[0] == 'b' else 'N'
        return None

    def _collect_candidates(self, sheet_entries, case) -> List[Dict]:
        """
        sheet配下のエントリからケースに一致するログ候補を収集する
        候補 = (a) sheet/B(or N)/ケース.zip 等のアーカイブファイル
               (b) sheet/B/ケース/ 等の直接フォルダ（中に画像）
               (c) sheet/Bシリーズ/ケース.png 等の直下画像ファイル
        """
        case_key = _strip_markers(_norm(case.case_id))
        swi_key = _strip_markers(_norm(case.swi_id)) if case.swi_id else ""
        mentioned = [_norm(n) for n in case.mentioned_log_names]
        # 言及名の変形（例: 「No1」→「1」。フォルダ名が番号のみのケースに対応）
        mentioned_variants = list(mentioned)
        for mn in mentioned:
            m = re.match(r'^no(\d+)$', mn)
            if m:
                mentioned_variants.append(m.group(1))

        candidates: List[Dict] = []
        seen = set()
        for name, info in sheet_entries:
            if name in seen:
                continue
            # パスを構成要素に分解（sheet名の後の部分）
            rel = self._relative_parts(name, case.sheet_name)
            if rel is None:
                continue
            # 深さ制限: sheet/[モデル]/[ケースfolder]/entry 等の実ログ構造は許容する
            # （例: ログ/5.テスト項目(...)/S/SWI-...-V1/SWI-...-V1.png は3階層）
            # 候補はケースID/SWI ID/言及名の厳密一致で選別されるため、
            # 深い階層でも誤一致のリスクは低い。テストコード等の極端に深い階層のみ除外
            if len(rel) > 5 and not name.endswith('/'):
                continue
            # 先頭がモデルフォルダ（B/N、Bシリーズ/Nシリーズ）ならモデルを判定
            model = None
            parts = list(rel)
            if parts:
                detected = self._detect_model_folder(parts[0])
                if detected:
                    model = detected
                    parts = parts[1:]

            # ベース名はパスの最後の構成要素（ファイル名/フォルダ名）を採用する
            # （3階層構造対応: 例 S/SWI-...-V1/SWI-...-V1.png → SWI-...-V1.png）
            base = parts[-1] if parts else ""
            if not base:
                continue
            is_dir = name.endswith('/') or (info.is_dir() if hasattr(info, 'is_dir') else False)
            ext = os.path.splitext(base)[1].lower()
            is_archive = ext in ARCHIVE_EXTS and not is_dir
            is_image = ext in IMAGE_EXTS and not is_dir
            is_wave = ext in WAVE_EXTS and not is_dir

            # フル名称（拡張子付き）とステム（拡張子なし）の両方を正規化
            norm_full = _norm(base)
            stem = os.path.splitext(base)[0] if (is_archive or is_image or is_wave) else base
            cand_key = _strip_markers(_norm(stem))

            # ケース一致判定（ケースID/SWI IDの完全一致、またはバージョン無視一致）
            matched = False
            if case_key and cand_key == case_key:
                matched = True
            elif swi_key and cand_key == swi_key:
                matched = True
            # フォルダの場合は「フォルダ名がケースID/SWI IDを含む」も許容（例: 10－2）
            elif is_dir and case_key and (case_key == cand_key or cand_key.endswith('-' + case_key)):
                matched = True
            if not matched:
                # 備考で言及されたログ名による一致
                # （例: 備考「10-12-1」→ N/10-12-1.zip、備考「No1」→ B/1/ フォルダ）
                for mv in mentioned_variants:
                    if mv and (mv == cand_key or mv == norm_full):
                        matched = True
                        break
                if not matched:
                    continue

            # 7z未対応のものは候補から除外（抽出できないため）
            if is_archive and ext == '.7z' and not HAS_PY7ZR:
                logger.warning(f"7zログ {name} はpy7zr未導入のためスキップします")
                continue

            # 二回目判定（パス全体に二回目/2回目を含むか）
            path_norm = _norm(name)
            has_2nd = bool(re.search(r'(二回目|2回目)', path_norm))
            # 日付接尾辞判定（例: 10-12-1_0901.zip。再実施分の新しいログを優先する）
            has_date = bool(re.search(r'[-_]0[89]\d{2}(?:\.[a-z0-9]+)?$', path_norm))

            # 備考で言及されたログ名に一致するか（フル名称・ステムの両方で判定）
            mentioned_match = False
            for mn in mentioned:
                if not mn:
                    continue
                if mn == norm_full or mn in norm_full or norm_full in mn:
                    mentioned_match = True
                    break
                if mn == cand_key or mn in cand_key or cand_key in mn:
                    mentioned_match = True
                    break

            entry_type = ('archive' if is_archive else
                          ('image' if is_image else
                           ('wave' if is_wave else 'dir')))
            # フォルダの実体判定: 末尾/か、エントリがディレクトリ属性
            if entry_type == 'dir' and not (name.endswith('/') or (hasattr(info, 'is_dir') and info.is_dir())):
                # 拡張子なしファイル等の誤検出を避けるため、配下エントリがあるか確認
                has_children = any(other != name and other.startswith(name.rstrip('/') + '/')
                                   for other, _ in sheet_entries)
                if not has_children:
                    continue

            cand = {
                'name': name,
                'base': base,
                'type': entry_type,
                'ext': ext,
                'model': model,
                'has_2nd': has_2nd,
                'has_date': has_date,
                'mentioned_match': mentioned_match,
                'info': info,
            }
            candidates.append(cand)
            seen.add(name)
        return candidates

    def _collect_direct_logs(self, direct_cands: List[Dict], case: SWITestCase) -> Tuple[List[Tuple[str, bytes]], List[Tuple[str, str]]]:
        """
        直下画像/波形候補から（優先モデルで絞り込んで）全てのログを収集する
        B/N両機種のチェックがあるケースでは両方の証跡をAIに渡す
        モデルごとに波形ファイル（wgd7）があれば画像の代わりに波形を採用する
        """
        prefer = case.prefer_models
        chosen = direct_cands
        if prefer:
            preferred = [c for c in direct_cands if c['model'] in prefer]
            if preferred:
                chosen = preferred
        # 安定ソート: B → N → 無機種、パス名順
        chosen = sorted(chosen, key=lambda c: ({'B': 0, 'N': 1}.get(c['model'], 2), c['name']))

        images: List[Tuple[str, bytes]] = []
        waves: List[Tuple[str, str]] = []
        # モデルごとにグループ化（None=モデルフォルダ外も1グループ）
        for m in ('B', 'N', None):
            group = [c for c in chosen if c['model'] == m]
            if not group:
                continue
            g_images: List[Tuple[str, bytes]] = []
            g_waves: List[Tuple[str, bytes]] = []
            for c in group:
                try:
                    data = self.zf.read(c['info'])
                except Exception as e:
                    logger.error(f"ログの読み込みに失敗 ({c['name']}): {e}")
                    continue
                if c['type'] == 'wave':
                    g_waves.append((c['name'], data))
                else:
                    g_images.append((c['name'], data))
            if g_waves:
                # 波形ファイルがある機種は画像の代わりに波形データを渡す
                waves.extend(self._select_waves(g_waves, f"直下波形({m or '共通'})"))
            else:
                images.extend(self._prefer_2nd_images(g_images, f"直下画像({m or '共通'})"))
        return images, waves

    def _relative_parts(self, entry_name: str, sheet_name: str) -> Optional[List[str]]:
        """エントリパスからsheetフォルダ以降の構成要素を取り出す
        sheetフォルダの判定はsheet名全体に加え括弧内の核心名でも行う
        （例: sheet「5.テスト項目Test item(パルス再生)」↔ フォルダ「パルス再生機能」）"""
        keys = _sheet_keys(sheet_name)
        parts = [p for p in entry_name.split('/') if p]
        for i, p in enumerate(parts):
            np = _norm(p)
            if any(key and (key in np or np in key) for key in keys):
                return parts[i + 1:]
        # sheetフォルダが特定できない場合: トップフォルダをsheetフォルダ扱いとして
        # 読み飛ばす（例: エビデンス/SWI_01_01_06-19.zip → SWI_01_01_06-19.zip）
        # ただしトップがモデルフォルダ（B/2-17.png 等）の場合はそのまま返す
        if len(parts) > 1 and not self._detect_model_folder(parts[0]):
            return parts[1:]
        return parts

    def _select_candidate(self, candidates: List[Dict], case: SWITestCase) -> Optional[Dict]:
        """候補から1つ選ぶ（言及一致 > 二回目 > 日付付き > 機種一致）"""
        if not candidates:
            return None
        prefer_models = case.prefer_models

        def score(c):
            s = 0
            if c['mentioned_match']:
                s += 100
            if c['has_2nd']:
                s += 50
            if c.get('has_date'):
                s += 30
            if not prefer_models or c['model'] is None or c['model'] in prefer_models:
                s += 10
            return s

        ranked = sorted(candidates, key=lambda c: (-score(c), 0 if c['model'] == 'B' else 1,
                                                   len(c['name'])))
        top = ranked[0]
        logger.debug(f"ケース {case.case_id}: 候補{[c['name'] for c in candidates]} → {top['name']}")
        return top

    def _select_candidates_per_model(self, candidates: List[Dict], case: SWITestCase) -> Tuple[List[Tuple[Optional[str], Dict]], List[str]]:
        """
        候補から機種ごとに最良の1つを選ぶ

        CheckにOK(B)・OK(N)など複数機種の実施記載があるケースでは、
        各機種のログをそれぞれAIに渡す必要があるため、機種ごとに
        最良候補を1つずつ選出する（例: B/10-7.zip と N/10-7.zip の両方）。
        片方の機種のログが見つからない場合は missing_models で通知する
        （テスト者のアップロード忘れ指摘に使用）。

        Returns:
            (selected_list, missing_models)
            selected_list: [(model, candidate), ...]
            missing_models: ログが見つからなかった機種のリスト（例: ["N"]）
        """
        prefer = case.prefer_models
        if len(prefer) < 2:
            # 単一機種（または記載なし）は従来どおり全体から1つ選ぶ
            return [(None, self._select_candidate(candidates, case))], []

        selected: List[Tuple[Optional[str], Dict]] = []
        missing: List[str] = []
        for m in sorted(prefer):
            model_cands = [c for c in candidates if c['model'] == m]
            if model_cands:
                selected.append((m, self._select_candidate(model_cands, case)))
            else:
                missing.append(m)
                logger.warning(f"ケース {case.case_id}: {m}機種のログが見つかりません"
                               f"（Check記載: OK({','.join(sorted(prefer))})）")
        if not selected:
            # 両機種ともモデルフォルダに無い（直下配置等）→ 従来どおり全体から1つ
            return [(None, self._select_candidate(candidates, case))], []
        return selected, missing

    def _extract_log_content(self, cand: Dict, model: Optional[str], sheet_name: str) -> Tuple[List[Tuple[str, bytes]], List[Tuple[str, str]]]:
        """
        選択した候補（アーカイブ or フォルダ）からログ内容を抽出する

        波形ファイル（wgd7）が含まれる場合は画像の代わりに波形データの
        テキストを返す（wgd7が波形データ本体であり、pngはそのグラフ化画像
        に過ぎないため、波形テキストの方が情報量が多い）
        """
        if cand['type'] == 'archive':
            data = self.zf.read(cand['info'])
            images, waves = self._logs_from_archive_bytes(data, cand['ext'], cand['name'], model)
        else:
            images, waves = self._logs_from_dir(cand['name'], sheet_name, model)
        if waves:
            # 波形ファイルがある場合は画像を添付しない
            logger.info(f"ログ {cand['name']}: 波形ファイル(wgd7)を検出したため画像の代わりに"
                        f"波形データ{len(waves)}件を使用")
            return [], waves
        return images, []

    def _logs_from_archive_bytes(self, data: bytes, ext: str, label: str, model: Optional[str]) -> Tuple[List[Tuple[str, bytes]], List[Tuple[str, str]]]:
        """ネストzip/7zのバイト列から画像/波形を抽出（内部に二回目フォルダがあれば優先）"""
        images: List[Tuple[str, bytes]] = []
        waves: List[Tuple[str, str]] = []
        # 拡張子と実際の形式が異なるケースに対応: マジックナンバーで実際の形式を判定
        # （例: 中身が7zなのに .zip というファイル名のログアーカイブ）
        if data[:4] in (b'PK\x03\x04', b'PK\x05\x06', b'PK\x07\x08'):
            ext = '.zip'
        elif data[:6] == b"7z\xbc\xaf'\x1c":
            ext = '.7z'
        if ext == '.zip':
            nested = zipfile.ZipFile(io.BytesIO(data))
            for info in nested.infolist():
                name = self._decode_name(info)
                if info.is_dir() if hasattr(info, 'is_dir') else name.endswith('/'):
                    continue
                entry_ext = os.path.splitext(name)[1].lower()
                disp = f"{model}/{name}" if model else name
                if entry_ext in IMAGE_EXTS:
                    images.append((disp, nested.read(info)))
                elif entry_ext in WAVE_EXTS:
                    waves.append((disp, nested.read(info)))
        elif ext == '.7z' and HAS_PY7ZR:
            # py7zr 1.xはメモリ上のdict抽出に対応していないため一時ディレクトリに展開する
            import py7zr
            import tempfile
            with tempfile.TemporaryDirectory(prefix='swi_7z_') as td:
                with py7zr.SevenZipFile(io.BytesIO(data)) as z7:
                    z7.extractall(td)
                for root, _, files in os.walk(td):
                    for fn in sorted(files):
                        entry_ext = os.path.splitext(fn)[1].lower()
                        if entry_ext not in IMAGE_EXTS and entry_ext not in WAVE_EXTS:
                            continue
                        rel = os.path.relpath(os.path.join(root, fn), td).replace('\\', '/')
                        disp = f"{model}/{rel}" if model else rel
                        with open(os.path.join(root, fn), 'rb') as f:
                            if entry_ext in IMAGE_EXTS:
                                images.append((disp, f.read()))
                            else:
                                waves.append((disp, f.read()))
        images = self._prefer_2nd_images(images, label)
        waves = self._select_waves(waves, label)
        return images, waves

    def _logs_from_dir(self, dir_name: str, sheet_name: str, model: Optional[str]) -> Tuple[List[Tuple[str, bytes]], List[Tuple[str, str]]]:
        """zip内のディレクトリ直下（再帰）から画像/波形を抽出"""
        prefix = dir_name.rstrip('/') + '/'
        images: List[Tuple[str, bytes]] = []
        waves: List[Tuple[str, bytes]] = []
        for name, info in self.entries:
            if name == dir_name or not name.startswith(prefix):
                continue
            if name.endswith('/'):
                continue
            entry_ext = os.path.splitext(name)[1].lower()
            # 表示名はsheetフォルダからの相対パス（B/Nの区別が分かるように）
            rel = self._relative_parts(name, sheet_name)
            disp = "/".join(rel) if rel else name
            if entry_ext in IMAGE_EXTS:
                images.append((disp, self.zf.read(info)))
            elif entry_ext in WAVE_EXTS:
                waves.append((disp, self.zf.read(info)))
        images = self._prefer_2nd_images(images, dir_name)
        waves = self._select_waves(waves, dir_name)
        return images, waves

    @staticmethod
    def _select_waves(waves: List[Tuple[str, bytes]], label: str) -> List[Tuple[str, str]]:
        """
        波形ファイル候補を選別してテキスト化する
        （二回目優先 → [重複]表記の除外 → 機種あたり上限 → 間引きテキスト化）
        """
        if not waves:
            return []
        # 二回目の波形があればそれを優先する
        second = [(n, b) for n, b in waves if re.search(r'(二回目|2回目)', _norm(n))]
        if second:
            logger.info(f"ログ {label}: 二回目の波形を優先（{len(second)}/{len(waves)}件が二回目）")
            waves = second
        # [xxx.wgd7] 形式の括弧名は古い採取分の重複の可能性が高いため、
        # 非括弧名の波形があれば括弧名を除外する
        non_bracket = [(n, b) for n, b in waves if not os.path.basename(n).startswith('[')]
        if non_bracket and len(non_bracket) < len(waves):
            logger.info(f"ログ {label}: 括弧名の重複波形を除外（{len(waves) - len(non_bracket)}件）")
            waves = non_bracket
        # 上限適用
        if len(waves) > MAX_WAVES_PER_MODEL:
            waves = waves[:MAX_WAVES_PER_MODEL]
        return [(disp, _wgd7_to_prompt_text(data, disp)) for disp, data in waves]

    @staticmethod
    def _prefer_2nd_images(images: List[Tuple[str, bytes]], label: str) -> List[Tuple[str, bytes]]:
        """二回目フォルダ内の画像があればそれを優先する"""
        if not images:
            return []
        second = [(n, b) for n, b in images if re.search(r'(二回目|2回目)', _norm(n))]
        if second:
            logger.info(f"ログ {label}: 二回目画像を優先（{len(second)}/{len(images)}枚が二回目）")
            return second
        return images


def _wgd7_to_prompt_text(data: bytes, disp_name: str) -> str:
    """
    wgd7波形ファイル（PANATERM波形CSV）の内容をプロンプト用テキストに変換する

    ファイル構造:
    - ヘッダ: ToolVersion / Model / MOTOR PRODUCT ID / WAVE GRAPH DATE /
      WAVE GRAPH STATUS（信号番号・サンプリング間隔等）→ 全て含める
    - WAVE GRAPH DATA行: サンプリング値（1行=1サンプル。
      4000行超になるため MAX_WGD7_DATA_LINES 行を超える場合は間引く）
    - 末尾: PARAMETER / CSV END → 最後の数行のみ

    間引きは全体の傾向を維持するため等間隔（末尾行も保持）。
    """
    try:
        text = data.decode('utf-8-sig')
    except UnicodeDecodeError:
        try:
            text = data.decode('cp932')
        except UnicodeDecodeError:
            text = data.decode('utf-8', errors='replace')

    lines = text.splitlines()
    # データ行の範囲を特定
    data_idx = [i for i, ln in enumerate(lines) if ln.startswith('WAVE GRAPH DATA')]
    if not data_idx:
        # データ行がない場合はそのまま（長さ制限のみ）
        return _truncate(text, 30000)

    first, last = data_idx[0], data_idx[-1]
    header = lines[:first]
    data_lines = lines[first:last + 1]
    tail = lines[last + 1:]
    # 末尾（PARAMETER/CSV END等）は最後の5行のみ
    if len(tail) > 5:
        tail = tail[-5:]

    n = len(data_lines)
    if n <= MAX_WGD7_DATA_LINES:
        kept = data_lines
        note = ""
    else:
        step = -(-n // MAX_WGD7_DATA_LINES)  # ceil(n / MAX)
        kept = data_lines[::step]
        if kept[-1] != data_lines[-1]:
            kept.append(data_lines[-1])
        note = (f"# ※ サンプリングデータは全{n}行のうち{step}行おきに間引き表示"
                f"（サンプリング間隔はWAVE GRAPH STATUS SAMPLING行を参照）")

    parts = ["\n".join(header)]
    if note:
        parts.append(note)
    parts.append("\n".join(kept))
    if tail:
        parts.append("\n".join(tail))
    result = "\n".join(parts)
    logger.info(f"波形ファイル {disp_name}: 全{n}行のデータから"
                f"{len(kept)}行を抽出（プロンプト用テキスト{len(result)}文字）")
    return result


# ================= SWIチャンク生成 =================

def build_swi_chunks(
    cases: List[SWITestCase],
    filename: str,
    log_finder: Optional[SWILogFinder],
) -> Tuple[List[ExcelChunk], List[PointOutItem]]:
    """
    テストケースからレビュー用チャンク（1ケース=1チャンク）を生成する

    - ログ言及あり → ログzipから画像/波形を抽出してチャンクに添付
      （波形ファイルwgd7がある場合は画像の代わりに波形テキストを添付。
        CheckにOK(B)・OK(N)の両機種記載がある場合は両機種のログを添付）
    - ログ言及ありだが画像・波形ともなし → 「ログ未アップロード」の自動指摘を生成
      （備考テキストのレビュー自体はテキストのみチャンクで実施する）
    - 複数機種チェックで片方の機種のログのみ未検出 → 「片機種のログ未検出」の自動指摘

    Returns:
        (chunks, auto_points)
    """
    chunks: List[ExcelChunk] = []
    auto_points: List[PointOutItem] = []

    for case in cases:
        images: List[Tuple[str, bytes]] = []
        waves: List[Tuple[str, str]] = []
        log_desc = ""
        missing_models: List[str] = []
        if case.log_mentioned and log_finder is not None:
            try:
                images, waves, log_desc, missing_models = log_finder.find_case_log(case)
            except Exception as e:
                logger.error(f"ケース {case.case_id} のログ検索に失敗: {e}")

        if case.log_mentioned and log_finder is not None and missing_models and (images or waves):
            # Checkに複数機種（OK(B)・OK(N)）の記載があるのに片方の機種のログが
            # 見つからない → テスト者のアップロード忘れを指摘
            for m in missing_models:
                others = sorted(case.prefer_models - {m})
                auto_points.append(PointOutItem(
                    id=str(uuid.uuid4()),
                    category=SWI_SKILL_CAUSE_CATEGORY,
                    severity="中",
                    location=f"{case.sheet_name} {case.case_id}（行{case.row}）",
                    description=(f"CheckにOK({','.join(sorted(case.prefer_models))})と複数機種の実施記載が"
                                 f"ありますが、{m}機種のログがログzip内に見つかりません"
                                 f"（{'・'.join(others)}機種のログは検出済み）。"
                                 "テスト実施者のログのアップロード忘れの可能性があります。"),
                    suggestion=f"{m}機種のログを確認し、ログzipに追加してください。",
                    status=ReviewStatus.pending
                ))

        if case.log_mentioned and not images and not waves:
            # ログの記載があるのに画像も波形も見つからない → テスト者のアップロード忘れを指摘
            if log_finder is None:
                desc = ("備考にログの取得が記載されていますが、ログzipがアップロードされていません。"
                        "テスト実施者のログのアップロード忘れの可能性があります。")
            else:
                desc = (f"備考にログの取得が記載されていますが、ログzip内に該当ケース"
                        f"（{case.case_id}）のログが見つかりません。"
                        "テスト実施者がログをアップロードしていない可能性があります。")
            auto_points.append(PointOutItem(
                id=str(uuid.uuid4()),
                category=SWI_SKILL_CAUSE_CATEGORY,
                severity="中",
                location=f"{case.sheet_name} {case.case_id}（行{case.row}）",
                description=desc,
                suggestion="該当テストケースのログを確認し、ログzipに追加してください。",
                status=ReviewStatus.pending
            ))

        text = _build_case_text(case, filename, images, waves, log_desc)
        chunk_id = f"{filename}_{case.sheet_name}_{case.case_id}_r{case.row}"
        label = f"{filename} - {case.sheet_name} - {case.case_id}"
        chunks.append(ExcelChunk(
            chunk_id=chunk_id,
            label=label,
            text_content=text,
            source_file=filename,
            sheet_name=case.sheet_name,
            images=images,
            prompt_kind='swi',
            swi_location=f"{case.sheet_name} {case.case_id}（行{case.row}）",
        ))

    return chunks, auto_points


def _build_case_text(case: SWITestCase, filename: str,
                     images: List[Tuple[str, bytes]],
                     waves: List[Tuple[str, str]],
                     log_desc: str) -> str:
    """1テストケースのプロンプト用テキストを構築する"""
    lines = []
    lines.append(f"【ファイル名】: {filename}")
    lines.append(f"【シート名】: {case.sheet_name}")
    id_part = case.case_id + (f" [{case.swi_id}]" if case.swi_id else "")
    lines.append(f"【テストケース】: {id_part}（Excel行{case.row}）")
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
            # 波形ファイル（wgd7）を画像の代わりにテキストで提供する
            w_names = ", ".join(n for n, _ in waves)
            lines.append(f"【ログ】: {log_desc} → 波形ファイル（wgd7）{len(waves)}件を添付: {w_names}")
            for i, (w_name, w_text) in enumerate(waves, start=1):
                lines.append(f"【波形ログ{i}: {w_name}】（PANATERM波形データ。"
                             "WAVE GRAPH DATA行=サンプリング値、ヘッダのSAMPLING行=サンプリング間隔[us]）")
                lines.append(w_text)
        elif images:
            img_names = ", ".join(n.split('/')[-1] for n, _ in images)
            lines.append(f"【ログ】: {log_desc}（二回目優先で選択）→ 画像 {len(images)}枚を添付: {img_names}")
        else:
            lines.append("【ログ】: 備考にログの記載がありますが、ログzip内に対応するログ画像が見つかりませんでした")
    else:
        lines.append("【ログ】: このケースにはログの記載はありません（備考記載内容のみでレビュー）")

    return "\n".join(lines)


def is_swi_file(filename: str) -> bool:
    """ファイル名からSWI帳票かどうかを判定する
    （SWIを含む、または「ソフトウェア結合テスト」を含むファイル名。
      例: 【管理L5】【応用IO】パルス再生機能_ソフトウェア結合テスト成績書(A7B).xlsx）"""
    base = os.path.splitext(os.path.basename(filename))[0]
    return 'swi' in base.lower() or 'ソフトウェア結合テスト' in base