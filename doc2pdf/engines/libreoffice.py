# -*- coding: utf-8 -*-
"""LibreOffice 无头模式转换。"""

import os
import shutil
import subprocess
from pathlib import Path
from typing import Optional

from ..context import Context
from ..errors import ConversionError, DependencyError
from ..logging_setup import LOG
from ..utils import ensure_parent, verify_pdf, workspace


def find_libreoffice(explicit: Optional[str] = None) -> Optional[str]:
    if explicit:
        candidate = Path(explicit)
        if candidate.is_file():
            return str(candidate)
        raise DependencyError("指定的 LibreOffice 不存在: %s" % explicit)

    for name in ("soffice.exe", "soffice"):
        found = shutil.which(name)
        if found:
            return found

    roots = [os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"),
             os.environ.get("ProgramW6432")]
    for root in roots:
        if not root:
            continue
        candidate = Path(root) / "LibreOffice" / "program" / "soffice.exe"
        if candidate.is_file():
            return str(candidate)
    return None


def convert_with_libreoffice(src: Path, dst: Path, ctx: Context) -> None:
    soffice = find_libreoffice(ctx.libreoffice)
    if not soffice:
        raise DependencyError("未找到 LibreOffice，可通过 --libreoffice 指定 soffice.exe")

    with workspace("doc2pdf_lo_", ctx.keep_temp) as work:
        local_src = work / ("input" + src.suffix.lower())
        shutil.copy2(str(src), str(local_src))
        profile = (work / "profile").resolve()
        cmd = [
            soffice,
            "-env:UserInstallation=%s" % profile.as_uri(),
            "--headless",
            "--norestore",
            "--convert-to", "pdf",
            "--outdir", str(work),
            str(local_src),
        ]
        LOG.debug("执行 LibreOffice: %s", " ".join(cmd))
        try:
            completed = subprocess.run(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=ctx.timeout,
            )
        except subprocess.TimeoutExpired as exc:
            raise ConversionError("LibreOffice 转换超时（%ss）" % ctx.timeout) from exc

        generated = work / "input.pdf"
        if not generated.exists():
            message = (completed.stderr or completed.stdout or b"").decode("utf-8", "replace")
            raise ConversionError("LibreOffice 转换失败: %s" % message.strip()[:500])
        ensure_parent(dst)
        shutil.copy2(str(generated), str(dst))
    verify_pdf(dst)
