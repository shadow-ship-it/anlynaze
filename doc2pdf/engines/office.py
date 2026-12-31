# -*- coding: utf-8 -*-
"""Microsoft Office / WPS COM 转换。"""

from pathlib import Path
from typing import Tuple

from ..com import ComSession
from ..constants import (
    PP_SAVE_AS_PDF,
    PPT_EXTS,
    WD_FORMAT_PDF,
)
from ..context import Context
from ..logging_setup import LOG
from ..utils import verify_pdf


def _open_word_document(app: object, src: Path, password) -> object:
    args: Tuple[object, ...] = (str(src), False, True, False)
    if password:
        args += (password,)
    return app.Documents.Open(*args)


def _export_word_document(doc: object, dst: Path) -> None:
    try:
        doc.ExportAsFixedFormat(str(dst), WD_FORMAT_PDF)
        if dst.exists() and dst.stat().st_size > 100:
            return
    except Exception as exc:  # noqa: BLE001
        LOG.debug("ExportAsFixedFormat 失败，尝试 SaveAs: %s", exc)
    doc.SaveAs(str(dst), WD_FORMAT_PDF)


def convert_with_word(src: Path, dst: Path, ctx: Context,
                      session: ComSession) -> None:
    app = session.get("word")
    doc = None
    try:
        doc = _open_word_document(app, src, ctx.password)
        try:
            doc.TrackRevisions = False
        except Exception:
            pass
        _export_word_document(doc, dst)
    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception:
                session.reset("word")
    verify_pdf(dst)


def convert_with_wps(src: Path, dst: Path, ctx: Context,
                     session: ComSession) -> None:
    kind = "wps_ppt" if src.suffix.lower() in PPT_EXTS else "wps_word"
    app = session.get(kind)
    document = None
    try:
        if kind == "wps_word":
            args: Tuple[object, ...] = (str(src), False, True, False)
            if ctx.password:
                args += (ctx.password,)
            document = app.Documents.Open(*args)
            _export_word_document(document, dst)
        else:
            # WPS 演示的 Open/SaveAs 参数与 PowerPoint 基本一致
            document = app.Presentations.Open(str(src), True, False, False)
            try:
                document.SaveAs(str(dst), PP_SAVE_AS_PDF)
            except Exception:
                document.ExportAsFixedFormat(str(dst), 2)
    finally:
        if document is not None:
            try:
                if kind == "wps_word":
                    document.Close(0)
                else:
                    document.Close()
            except Exception:
                session.reset(kind)
    verify_pdf(dst)


def convert_with_powerpoint(src: Path, dst: Path, ctx: Context,
                            session: ComSession) -> None:
    app = session.get("ppt")
    presentation = None
    try:
        presentation = app.Presentations.Open(str(src), True, False, False)
        try:
            presentation.SaveAs(str(dst), PP_SAVE_AS_PDF)
        except Exception:
            presentation.ExportAsFixedFormat(str(dst), 2)
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                session.reset("ppt")
    verify_pdf(dst)
