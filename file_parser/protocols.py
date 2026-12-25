from __future__ import annotations

from pathlib import Path
from typing import List, Protocol, runtime_checkable

from .models import CheckReport, ElementRecord


@runtime_checkable
class ModelClient(Protocol):
    """视觉/文本模型抽象；首版适配 doc2llm，测试可注入假客户端。"""

    def analyze_image(self, image_path: Path, prompt: str) -> str:
        ...

    def complete_text(self, prompt: str) -> str:
        ...


@runtime_checkable
class Renderer(Protocol):
    """EMF/WMF 等矢量图转 PNG 的渲染抽象。"""

    def render_to_png(self, source: Path, output_png: Path) -> Path:
        ...


@runtime_checkable
class Rechecker(Protocol):
    """每趟产出后的同套 doc_check 复查抽象。"""

    def recheck(self, version_path: Path) -> CheckReport:
        ...


@runtime_checkable
class DocumentCodec(Protocol):
    """文档预检、元素清单扫描与产物校验（docx 及后续 PDF 分支共用）。"""

    def probe(self, path: Path) -> None:
        ...

    def scan_elements(self, path: Path) -> List[ElementRecord]:
        ...

    def validate(self, path: Path) -> None:
        ...
