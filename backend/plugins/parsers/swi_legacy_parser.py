#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SWI 阶段历史兼容解析插件 (StageParserProtocol 实现)。
无损封装 swi_legacy_core，确保既有 SWI 成绩书 + 日志压缩包功能零退化。
"""

import os
from typing import Any, Dict, Optional

from backend.contracts import DocumentParseResult, DocumentStage
from backend.exceptions import DocumentParseError
from backend.tools.swi_legacy_core import (
    SWILogFinder,
    build_swi_chunks,
    is_swi_file,
    read_swi_test_cases,
)


class SWILegacyParser:
    """SWI 成绩书兼容解析器插件（遵循 StageParserProtocol）。"""

    stage: DocumentStage = DocumentStage.swi

    def can_handle(self, filename: str, file_path: str = "") -> bool:
        ext = os.path.splitext(filename or "")[1].lower()
        return ext in (".xlsx", ".xlsm") and is_swi_file(filename)

    def parse(
        self,
        file_path: str,
        filename: str,
        chunk_max_chars: int = 36000,
        options: Optional[Dict[str, Any]] = None,
    ) -> DocumentParseResult:
        if not os.path.exists(file_path):
            raise DocumentParseError(f"SWI文件不存在: {file_path}")

        opts = options or {}
        selected_sheets = opts.get("selected_sheets")
        log_zip_path = opts.get("log_zip_path")

        log_finder = SWILogFinder(log_zip_path) if log_zip_path and os.path.exists(log_zip_path) else None
        try:
            cases = read_swi_test_cases(file_path, filename, selected_sheets=selected_sheets)
            chunks, auto_points = build_swi_chunks(cases, filename, log_finder)
        except Exception as exc:
            raise DocumentParseError(f"SWI解析失败 ({filename}): {exc}") from exc
        finally:
            if log_finder is not None:
                log_finder.close()

        return DocumentParseResult(
            source_file=filename,
            stage=DocumentStage.swi,
            global_digest_text=f"【SWI成績書】: {filename}（テストケース {len(cases)} 件）",
            chunks=chunks,
            sheet_skeletons=[],
            auto_points=auto_points,
            raw_workbook_meta={"num_cases": len(cases)},
        )
