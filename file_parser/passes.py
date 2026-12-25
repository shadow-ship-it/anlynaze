from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional

from .layout import OutputLayout
from .models import (
    CheckReport,
    ElementRecord,
    IssueSet,
    PassResult,
    QualityGateResult,
)
from .protocols import ModelClient, Renderer


@dataclass
class PassContext:
    source_docx: Path
    input_version_id: str
    input_docx: Path
    output_docx: Path
    work_dir: Path
    layout: OutputLayout
    check_report: CheckReport
    issues: IssueSet
    elements: List[ElementRecord]
    config: Any
    model_client: Optional[ModelClient] = None
    renderer: Optional[Renderer] = None
    baseline: Dict[str, Any] = field(default_factory=dict)


class BasePass:
    """处理趟协议基类。

    子类给出 name（如 table/image/heading）与固定的 version_id 槽位
    （v1/v2/v3）；engine 根据 enabled() 决定执行，按 run() 结果落新版本，
    接受前可用 quality_gate() 否决。
    """

    name: str = ""
    version_id: str = ""

    def __init__(
        self,
        *,
        name: Optional[str] = None,
        version_id: Optional[str] = None,
    ) -> None:
        if name is not None:
            self.name = name
        if version_id is not None:
            self.version_id = version_id

    def enabled(self, issues: IssueSet, config: Any) -> bool:
        raise NotImplementedError

    def run(self, ctx: PassContext) -> PassResult:
        raise NotImplementedError

    def quality_gate(
        self,
        before: CheckReport,
        after: CheckReport,
        result: PassResult,
        config: Any,
        baseline: Optional[CheckReport] = None,
    ) -> QualityGateResult:
        return QualityGateResult(accepted=True)
