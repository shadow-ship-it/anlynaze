from __future__ import annotations

from pathlib import Path
from functools import lru_cache
from typing import Optional

from PIL import Image, ImageDraw, ImageFont

from doc2llm.fsutil import prepare_file
from doc2llm.pdf2img.layout import PageLayout
from doc2llm.pdf2img.renderer import RenderedPage

TEXT_COLOR = (210, 30, 30)
IMAGE_COLOR = (30, 90, 220)
LABEL_BG = (255, 235, 120)


@lru_cache(maxsize=1)
def _load_font() -> ImageFont.ImageFont:
    for name in ("arial.ttf", "DejaVuSans.ttf"):
        try:
            return ImageFont.truetype(name, 16)
        except OSError:
            continue
    return ImageFont.load_default()


def _draw_box(
    draw: ImageDraw.ImageDraw,
    bbox,
    scale_x: float,
    scale_y: float,
    color,
    label: str,
    font: ImageFont.ImageFont,
    image_size,
) -> None:
    x0 = max(0, int(bbox[0] * scale_x))
    y0 = max(0, int(bbox[1] * scale_y))
    x1 = min(image_size[0], int(bbox[2] * scale_x))
    y1 = min(image_size[1], int(bbox[3] * scale_y))
    if x1 <= x0 or y1 <= y0:
        return
    draw.rectangle((x0, y0, x1, y1), outline=color, width=2)

    try:
        left, top, right, bottom = draw.textbbox((0, 0), label, font=font)
        label_w, label_h = right - left, bottom - top
    except Exception:
        label_w, label_h = 8 * len(label), 16

    text_x = x0
    text_y = y0 - label_h - 2
    if text_y < 0:
        text_y = y0 + 1
    if text_x + label_w + 2 > image_size[0]:
        text_x = max(0, image_size[0] - label_w - 2)
    draw.rectangle(
        (text_x, text_y, text_x + label_w + 2, text_y + label_h + 2), fill=LABEL_BG
    )
    draw.text((text_x + 1, text_y), label, fill=(0, 0, 0), font=font)


def annotate_page(
    rendered: RenderedPage,
    layout: PageLayout,
    output_path: Optional[Path] = None,
) -> Path:
    """Render a copy of the page image with block ids drawn on top."""
    if output_path is None:
        output_path = rendered.image_path.with_name(
            f"page-{rendered.page_no:04d}.annotated.png"
        )
    output_path = prepare_file(output_path, output_path.parent)

    with Image.open(rendered.image_path) as source:
        image = source.convert("RGB")
    draw = ImageDraw.Draw(image)
    font = _load_font()
    size = image.size

    for candidate in layout.text_candidates:
        _draw_box(
            draw,
            candidate.bbox,
            rendered.scale_x,
            rendered.scale_y,
            TEXT_COLOR,
            candidate.block_id,
            font,
            size,
        )
    for candidate in layout.image_candidates:
        _draw_box(
            draw,
            candidate.bbox,
            rendered.scale_x,
            rendered.scale_y,
            IMAGE_COLOR,
            candidate.image_id,
            font,
            size,
        )

    image.save(output_path, format="PNG")
    return output_path