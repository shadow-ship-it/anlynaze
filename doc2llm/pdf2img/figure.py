from __future__ import annotations

import hashlib
from io import BytesIO
from pathlib import Path
from typing import Optional

import pymupdf
from PIL import Image, ImageOps

from doc2llm.exceptions import FigureCropError
from doc2llm.fsutil import prepare_file
from doc2llm.logger import get_logger
from doc2llm.pdf2img.layout import ImageCandidate
from doc2llm.pdf2img.renderer import RenderedPage

log = get_logger()

FIGURE_PADDING_PT = 3.0
NATIVE_IMAGE_MAX_SIDE = 4096


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _limit_side(image: Image.Image, max_side: Optional[int]) -> Image.Image:
    if not max_side or max(image.size) <= max_side:
        return image
    ratio = max_side / max(image.size)
    size = (
        max(1, int(image.width * ratio)),
        max(1, int(image.height * ratio)),
    )
    return image.resize(size, Image.LANCZOS)


def _save_png(image: Image.Image, output_path: Path, max_side: Optional[int]) -> None:
    image = _limit_side(image, max_side)
    if image.mode not in ("RGB", "RGBA", "L"):
        image = image.convert("RGB")
    output_path = prepare_file(output_path, output_path.parent)
    image.save(output_path, format="PNG")


def _export_native_image(
    doc: pymupdf.Document,
    xref: int,
    output_path: Path,
    max_side: Optional[int],
) -> bool:
    try:
        info = doc.extract_image(xref)
        payload = info.get("image")
        if not payload:
            return False
        with Image.open(BytesIO(payload)) as source:
            image = ImageOps.exif_transpose(source)
            image.load()
            _save_png(image, output_path, max_side)
        return True
    except Exception as exc:
        log.debug("xref {} 原图导出失败，改用页面裁切: {}", xref, exc)
        return False


def crop_page_region(
    rendered: RenderedPage,
    bbox,
    output_path: Path,
    padding_pt: float = FIGURE_PADDING_PT,
    max_side: Optional[int] = None,
    source_path: Optional[Path] = None,
) -> Path:
    """Crop a PDF-coordinate rectangle from the rendered page image.

    ``source_path`` defaults to the unannotated page render; pass the annotated
    image to keep candidate boxes visible to the model.
    """
    try:
        rect = pymupdf.Rect(bbox)
    except Exception as exc:
        raise FigureCropError(f"裁图区域非法: {bbox!r}") from exc
    if rect.is_empty:
        raise FigureCropError(f"裁图区域为空: {bbox!r}")

    left = max(0, int((rect.x0 - padding_pt) * rendered.scale_x))
    top = max(0, int((rect.y0 - padding_pt) * rendered.scale_y))
    right = min(rendered.width_px, int((rect.x1 + padding_pt) * rendered.scale_x))
    bottom = min(rendered.height_px, int((rect.y1 + padding_pt) * rendered.scale_y))
    if right <= left or bottom <= top:
        raise FigureCropError(f"裁图区域超出页面: {bbox!r}")

    image_path = Path(source_path) if source_path is not None else rendered.image_path
    try:
        with Image.open(image_path) as source:
            crop = source.crop((left, top, right, bottom))
            _save_png(crop, output_path, max_side)
    except FigureCropError:
        raise
    except Exception as exc:
        raise FigureCropError(f"页面裁图失败: {exc}") from exc
    return output_path


def extract_figure_crop(
    doc: pymupdf.Document,
    rendered: RenderedPage,
    bbox,
    output_path: Path,
    candidate: Optional[ImageCandidate] = None,
    max_side: Optional[int] = None,
) -> Path:
    """Prefer the embedded bitmap; otherwise crop the rendered page region."""
    if (
        candidate is not None
        and candidate.kind == "bitmap"
        and candidate.xref > 0
        and _export_native_image(
            doc, candidate.xref, output_path, max_side or NATIVE_IMAGE_MAX_SIDE
        )
    ):
        return output_path
    return crop_page_region(
        rendered, bbox, output_path, max_side=max_side or NATIVE_IMAGE_MAX_SIDE
    )