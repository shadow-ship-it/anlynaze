# -*- coding: utf-8 -*-
"""archive 模式的统一转换调度。

所有格式最终归一到 `convert_file(src, dst, ctx)`：
PDF 复制、Office COM 转 PDF、TIFF 转图片型 PDF、ZIP 递归合并/拆分、
`.enc` 默认原样复制（`--enc-mode decrypt` 时解密后继续转换）。
"""

import shutil
from pathlib import Path
from typing import List, Optional

from .archives import extract_zip, merge_pdfs
from .com import ComSession
from .constants import (
    ENC_EXTS,
    IMAGE_EXTS,
    MAX_ARCHIVE_DEPTH,
    PDF_EXTS,
    PPT_EXTS,
    SUPPORTED_EXTS,
    TIFF_EXTS,
    WORD_EXTS,
    ZIP_EXTS,
)
from .context import Context
from .crypto import decrypt_enc
from .engines.images import convert_tiff
from .engines.registry import (
    convert_with_engine_chain,
    ole_engine_chains,
    ppt_candidates,
    word_candidates,
)
from .errors import ConversionError
from .logging_setup import LOG
from .utils import ensure_parent, natural_key, unique_dir, unique_path, verify_pdf, workspace


def convert_file(src: Path, dst: Path, ctx: Context,
                 depth: int = 0, session: Optional[ComSession] = None) -> Path:
    if depth > MAX_ARCHIVE_DEPTH:
        raise ConversionError("压缩/加密嵌套层级过深（>%d）" % MAX_ARCHIVE_DEPTH)
    if session is None:
        session = ComSession()
        try:
            return _convert_file(src, dst, ctx, depth, session)
        finally:
            session.close()
    return _convert_file(src, dst, ctx, depth, session)


def _convert_file(src: Path, dst: Path, ctx: Context, depth: int,
                  session: ComSession) -> Path:
    if not src.exists():
        raise ConversionError("文件不存在: %s" % src)
    ext = src.suffix.lower()

    if ext in ENC_EXTS:
        if ctx.enc_mode == "copy":
            LOG.info(".enc 暂不处理，原样复制: %s", src.name)
            ensure_parent(dst)
            shutil.copy2(str(src), str(dst))
            return dst
        return convert_enc(src, dst, ctx, depth, session)

    if not ctx.real_format_detection:
        return _convert_by_ext(src, dst, ctx, depth, session)

    from ingestion.detection import get_cached_detection

    from .format_routing import target_ext_for_real_format

    det = get_cached_detection(src)
    target_ext = target_ext_for_real_format(det, for_archive=True)
    if not target_ext:
        raise ConversionError(
            "真实格式不支持转换为 PDF：%s（识别为 %s，%s）"
            % (src.name, det.format, det.content_check)
        )
    if det.extension_mismatch:
        LOG.warning("真实格式与后缀不一致，按真实格式路由: %s（%s → %s）",
                    src, det.declared_ext or "无后缀", target_ext)
    if target_ext == ext:
        return _convert_by_ext(src, dst, ctx, depth, session)
    with workspace("doc2pdf_real_fmt_", ctx.keep_temp) as work:
        staged = work / (src.stem + target_ext)
        shutil.copy2(str(src), str(staged))
        return _convert_by_ext(staged, dst, ctx, depth, session)


def _convert_by_ext(src: Path, dst: Path, ctx: Context, depth: int,
                    session: ComSession) -> Path:
    ext = src.suffix.lower()

    if ext in PDF_EXTS:
        ensure_parent(dst)
        shutil.copy2(str(src), str(dst))
        verify_pdf(dst)
        return dst

    if ext in ZIP_EXTS:
        return convert_zip(src, dst, ctx, depth, session)

    if ext in TIFF_EXTS or ext in IMAGE_EXTS:
        convert_tiff(src, dst, ctx)
        return dst

    if ext in WORD_EXTS:
        convert_with_engine_chain(src, dst, ctx, session, word_candidates(ctx, ext))
        return dst

    if ext in PPT_EXTS:
        convert_with_engine_chain(src, dst, ctx, session, ppt_candidates(ctx))
        return dst

    if ext == ".ole":
        errors: List[str] = []
        for engines in ole_engine_chains(ctx):
            try:
                convert_with_engine_chain(src, dst, ctx, session, engines)
                return dst
            except Exception as exc:  # noqa: BLE001
                errors.append(str(exc))
        raise ConversionError("无法识别 OLE 文档类型: %s" % "；".join(errors))

    raise ConversionError("不支持的格式: %s" % ext)


def convert_zip(src: Path, dst: Path, ctx: Context, depth: int,
                session: ComSession) -> Path:
    with workspace("doc2pdf_zip_", ctx.keep_temp) as work:
        members = extract_zip(src, work / "content", ctx.password)
        candidates = [
            member for member in members
            if member.suffix.lower() in (SUPPORTED_EXTS | PDF_EXTS | IMAGE_EXTS)
        ]
        if ctx.enc_mode == "copy":
            # archive 模式只产出 PDF，无法容纳原样复制的 .enc，跳过并提示
            kept = []
            for member in candidates:
                if member.suffix.lower() in ENC_EXTS:
                    LOG.warning("archive 模式暂不处理压缩包内 .enc，已跳过: %s",
                                member.relative_to(work / "content"))
                else:
                    kept.append(member)
            candidates = kept
        candidates.sort(key=lambda item: natural_key(str(item.relative_to(work))))

        if not candidates:
            raise ConversionError(
                "压缩包中没有可转换为 PDF 的文档（.enc 默认原样复制，请使用 llm 模式）"
            )

        if ctx.zip_mode == "separate":
            base_dir = unique_dir(dst.with_suffix(""), ctx.overwrite)
            converted = 0
            for member in candidates:
                relative = member.relative_to(work / "content")
                member_dst = unique_path(
                    base_dir / relative.with_suffix(".pdf"), ctx.overwrite
                )
                try:
                    convert_file(member, member_dst, ctx, depth + 1, session=session)
                    converted += 1
                except Exception as exc:  # noqa: BLE001
                    LOG.warning("压缩包成员转换失败 %s: %s", relative, exc)
            if converted == 0:
                raise ConversionError("压缩包内文档全部转换失败")
            LOG.info("ZIP 独立输出 %d 个 PDF 到 %s", converted, base_dir)
            return base_dir

        pdf_parts: List[Path] = []
        for index, member in enumerate(candidates):
            part = work / ("part_%04d.pdf" % index)
            try:
                convert_file(member, part, ctx, depth + 1, session=session)
                pdf_parts.append(part)
            except Exception as exc:  # noqa: BLE001
                LOG.warning("压缩包成员转换失败 %s: %s", member.relative_to(work), exc)

        if not pdf_parts:
            raise ConversionError("压缩包内文档全部转换失败")
        merge_pdfs(pdf_parts, dst)
        LOG.info("ZIP 合并 %d 个文档 -> %s", len(pdf_parts), dst.name)
        return dst


def convert_enc(src: Path, dst: Path, ctx: Context, depth: int,
                session: ComSession) -> Path:
    with workspace("doc2pdf_enc_", ctx.keep_temp) as work:
        plain, kind = decrypt_enc(src, ctx, work)
        suffix = kind if kind in (".zip", ".pdf", ".tiff", ".ole", ".png", ".jpg",
                                  ".bmp", ".docx", ".pptx") else ".bin"
        payload = work / ("payload" + suffix)
        payload.write_bytes(plain)
        return convert_file(payload, dst, ctx, depth + 1, session=session)
