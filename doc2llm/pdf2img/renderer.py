from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import pymupdf
from PIL import Image

from doc2llm.exceptions import PDFParseError
from doc2llm.fsutil import prepare_dir, prepare_file
from doc2llm.logger import get_logger

log = get_logger()


@dataclass
class RenderedPage:
    page_no: int
    image_path: Path
    width_px: int
    height_px: int
    page_width_pt: float
    page_height_pt: float
    scale_x: float
    scale_y: float


class PageRenderer:
    """Render PDF pages to PNG with an optional long-side cap."""

    def __init__(
        self,
        doc: pymupdf.Document,
        dpi: int,
        max_image_side: int,
        output_dir: Path,
    ) -> None:
        self.doc = doc
        self.dpi = dpi
        self.max_image_side = max_image_side
        self.output_dir = prepare_dir(output_dir, output_dir.parent)

    def render(self, page_no: int) -> RenderedPage:
        try:
            page = self.doc[page_no - 1]
        except IndexError as exc:
            raise PDFParseError(f"页码越界: {page_no}") from exc

        page_width_pt = float(page.rect.width)
        page_height_pt = float(page.rect.height)
        if page_width_pt <= 0 or page_height_pt <= 0:
            raise PDFParseError(f"第 {page_no} 页尺寸非法")

        path = prepare_file(
            self.output_dir / f"page-{page_no:04d}.png", self.output_dir
        )
        try:
            pixmap = page.get_pixmap(dpi=self.dpi, alpha=False)
            pixmap.save(str(path))
        except Exception as exc:
            raise PDFParseError(f"第 {page_no} 页渲染失败: {exc}") from exc

        width_px, height_px = pixmap.width, pixmap.height
        if max(width_px, height_px) > self.max_image_side:
            with Image.open(path) as image:
                ratio = self.max_image_side / max(image.size)
                new_size = (
                    max(1, int(image.width * ratio)),
                    max(1, int(image.height * ratio)),
                )
                resized = image.convert("RGB").resize(new_size, Image.LANCZOS)
                resized.save(path, format="PNG")
                width_px, height_px = new_size
            log.debug(
                "第 {} 页超过长边上限，已缩放为 {}x{}", page_no, width_px, height_px
            )

        return RenderedPage(
            page_no=page_no,
            image_path=path,
            width_px=width_px,
            height_px=height_px,
            page_width_pt=page_width_pt,
            page_height_pt=page_height_pt,
            scale_x=width_px / page_width_pt,
            scale_y=height_px / page_height_pt,
        )