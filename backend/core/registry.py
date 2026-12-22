#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
四大标准插件槽位注册与动态派发中心。
严格通过 contracts.py 中的 Protocol 接口管理插件，核心层零业务硬编码。
"""

from typing import Dict, List, Optional

from backend.contracts import (
    DocumentStage,
    ReportExporterProtocol,
    ReviewPipelineProtocol,
    SkillProviderProtocol,
    StageParserProtocol,
)
from backend.exceptions import UnsupportedFileFormatError


class PluginRegistry:
    """集中管理 Parser / SkillProvider / ReviewPipeline / ReportExporter 四大槽位。"""

    def __init__(self):
        self._parsers: List[StageParserProtocol] = []
        self._parsers_by_stage: Dict[DocumentStage, StageParserProtocol] = {}
        self._pipelines_by_stage: Dict[DocumentStage, ReviewPipelineProtocol] = {}
        self._skill_provider: Optional[SkillProviderProtocol] = None
        self._exporter: Optional[ReportExporterProtocol] = None

    def register_parser(self, parser: StageParserProtocol, priority_first: bool = False) -> None:
        if not isinstance(parser, StageParserProtocol):
            raise TypeError(f"解析器未实现 StageParserProtocol: {type(parser).__name__}")
        if priority_first:
            self._parsers.insert(0, parser)
        else:
            self._parsers.append(parser)
        self._parsers_by_stage[parser.stage] = parser

    def resolve_parser(self, filename: str, file_path: str = "") -> StageParserProtocol:
        for parser in self._parsers:
            if parser.can_handle(filename, file_path):
                return parser
        raise UnsupportedFileFormatError(f"未找到可处理该文件的解析器插件: {filename}")

    def get_parser(self, stage: DocumentStage) -> StageParserProtocol:
        if stage not in self._parsers_by_stage:
            raise KeyError(f"阶段 {stage.value} 尚未注册解析器插件")
        return self._parsers_by_stage[stage]

    def register_pipeline(self, pipeline: ReviewPipelineProtocol) -> None:
        if not isinstance(pipeline, ReviewPipelineProtocol):
            raise TypeError(f"流水线未实现 ReviewPipelineProtocol: {type(pipeline).__name__}")
        self._pipelines_by_stage[pipeline.stage] = pipeline

    def get_pipeline(self, stage: DocumentStage) -> ReviewPipelineProtocol:
        if stage not in self._pipelines_by_stage:
            raise KeyError(f"阶段 {stage.value} 尚未注册推理流水线插件")
        return self._pipelines_by_stage[stage]

    def set_skill_provider(self, provider: SkillProviderProtocol) -> None:
        if not isinstance(provider, SkillProviderProtocol):
            raise TypeError(f"规则提供者未实现 SkillProviderProtocol: {type(provider).__name__}")
        self._skill_provider = provider

    def get_skill_provider(self) -> SkillProviderProtocol:
        if self._skill_provider is None:
            raise RuntimeError("尚未注册 SkillProviderProtocol 插件")
        return self._skill_provider

    def set_exporter(self, exporter: ReportExporterProtocol) -> None:
        if not isinstance(exporter, ReportExporterProtocol):
            raise TypeError(f"导出器未实现 ReportExporterProtocol: {type(exporter).__name__}")
        self._exporter = exporter

    def get_exporter(self) -> ReportExporterProtocol:
        if self._exporter is None:
            raise RuntimeError("尚未注册 ReportExporterProtocol 插件")
        return self._exporter
