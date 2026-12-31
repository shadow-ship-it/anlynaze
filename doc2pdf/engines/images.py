# -*- coding: utf-8 -*-
"""Pillow 图像处理。

- convert_tiff            archive 模式：多页 TIFF -> 图片型 PDF
- convert_tiff_pages_to_png  LLM 模式：逐页无损 PNG
- convert_bmp_to_png       BMP 无损转 PNG
"""

from pathlib import Path
from typing import List, Optional, Tuple

from ..context import Context
from ..errors import ConversionError, DependencyError
from ..utils import ensure_parent, unique_path, verify_pdf, verify_png


def _open_pillow():
    try:
        from PIL import Image, ImageSequence
    except ImportError as exc:
        raise DependencyError("缺少 Pillow，请执行: pip install pillow") from exc
    return Image, ImageSequence


def convert_tiff(src: Path, dst: Path, ctx: Context) -> None:
    Image, ImageSequence = _open_pillow()

    frames: List[object] = []
    try:
        with Image.open(str(src)) as image:
            for page in ImageSequence.Iterator(image):
                frames.append(page.convert("RGB"))
            if not frames:
                raise ConversionError("TIFF 中没有可转换的页面")

            dpi = image.info.get("dpi") or (200, 200)
            try:
                resolution = float(dpi[0])
            except (TypeError, ValueError, IndexError):
                resolution = 200.0
            if not 50 <= resolution <= 1200:
                resolution = 200.0

            ensure_parent(dst)
            frames[0].save(
                str(dst),
                "PDF",
                resolution=resolution,
                save_all=True,
                append_images=frames[1:],
            )
    finally:
        for frame in frames:
            try:
                frame.close()
            except Exception:
                pass
    verify_pdf(dst)


def _normalize_dpi(dpi) -> Optional[Tuple[float, float]]:
    if not (isinstance(dpi, (tuple, list)) and len(dpi) >= 2):
        return None
    try:
        return (float(dpi[0]), float(dpi[1]))
    except (TypeError, ValueError):
        return None


def convert_tiff_pages_to_png(src: Path, out_dir: Path,
                              ctx: Context) -> List[Tuple[Path, int]]:
    """把多页 TIFF 逐页无损输出为 PNG。"""
    Image, ImageSequence = _open_pillow()

    ensure_parent(out_dir / "page_0001.png")
    pages: List[Tuple[Path, int]] = []
    with Image.open(str(src)) as image:
        dpi = _normalize_dpi(image.info.get("dpi"))
        icc_profile = image.info.get("icc_profile")

        for index, page in enumerate(ImageSequence.Iterator(image), start=1):
            original = page.copy()
            frame = original
            try:
                target = unique_path(
                    out_dir / ("page_%04d.png" % index), ctx.overwrite
                )
                if frame.mode in ("CMYK", "YCbCr", "F"):
                    frame = frame.convert("RGB")

                kwargs = {}
                if dpi:
                    kwargs["dpi"] = dpi
                if icc_profile:
                    kwargs["icc_profile"] = icc_profile
                try:
                    frame.save(str(target), "PNG", **kwargs)
                except Exception:
                    # 16 位/特殊模式无法直接写 PNG 时退化为 RGB
                    frame = frame.convert("RGB")
                    frame.save(str(target), "PNG")

                verify_png(target)
                pages.append((target, index))
            finally:
                if frame is not original:
                    try:
                        frame.close()
                    except Exception:
                        pass
                try:
                    original.close()
                except Exception:
                    pass
    return pages


def convert_bmp_to_png(src: Path, dst: Path, ctx: Context) -> None:
    Image, _ = _open_pillow()

    with Image.open(str(src)) as image:
        image.load()
        frame = image
        if image.mode not in ("1", "L", "LA", "P", "RGB", "RGBA"):
            frame = image.convert("RGB")
        kwargs = {}
        dpi = _normalize_dpi(image.info.get("dpi"))
        if dpi:
            kwargs["dpi"] = dpi
        icc_profile = image.info.get("icc_profile")
        if icc_profile:
            kwargs["icc_profile"] = icc_profile
        ensure_parent(dst)
        try:
            frame.save(str(dst), "PNG", **kwargs)
        except Exception:
            frame = frame.convert("RGB")
            frame.save(str(dst), "PNG")
    verify_png(dst)
