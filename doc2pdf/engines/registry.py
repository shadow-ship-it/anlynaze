# -*- coding: utf-8 -*-
"""引擎选择、降级链与瞬时 COM 错误重试。"""

from pathlib import Path
from typing import List, Sequence

from ..com import ComSession
from ..constants import PPT_EXTS
from ..context import Context
from ..errors import ConversionError
from ..logging_setup import LOG
from ..utils import ensure_parent
from .libreoffice import convert_with_libreoffice
from .office import convert_with_powerpoint, convert_with_word, convert_with_wps


def word_candidates(ctx: Context, ext: str) -> List[str]:
    engine = ctx.engine
    if engine == "auto":
        return ["wps", "word", "libreoffice"] if ext == ".wps" else ["word", "wps", "libreoffice"]
    if engine == "office":
        return ["word", "wps"]
    if engine == "word":
        return ["word"]
    if engine == "wps":
        return ["wps"]
    if engine == "libreoffice":
        return ["libreoffice"]
    if engine == "builtin":
        return []
    if engine == "powerpoint":
        raise ConversionError(
            "PowerPoint COM 无法打开文字类文档（%s），请使用 auto/word/office" % ext
        )
    raise ConversionError("未知转换引擎: %s" % engine)


def ppt_candidates(ctx: Context) -> List[str]:
    engine = ctx.engine
    if engine == "auto":
        return ["powerpoint", "wps", "libreoffice"]
    if engine == "office":
        return ["powerpoint", "wps"]
    if engine == "powerpoint":
        return ["powerpoint"]
    if engine == "wps":
        return ["wps"]
    if engine == "libreoffice":
        return ["libreoffice"]
    if engine == "builtin":
        return []
    if engine == "word":
        raise ConversionError("Word COM 无法打开演示文稿，请使用 auto/powerpoint/office")
    raise ConversionError("未知转换引擎: %s" % engine)


TRANSIENT_COM_MARKERS = (
    "-2147023174", "-2147023170", "-2147417846", "-2147418111",
    "rpc", "server execution failed", "call was rejected", "retrylater",
    "远程过程调用", "服务器运行失败", "被调用方拒绝",
)


def is_transient_com_error(exc: Exception) -> bool:
    text = str(exc).lower()
    return any(marker in text for marker in TRANSIENT_COM_MARKERS)


def run_engine(name: str, src: Path, dst: Path, ctx: Context,
               session: ComSession) -> None:
    if name == "word":
        convert_with_word(src, dst, ctx, session)
    elif name == "wps":
        convert_with_wps(src, dst, ctx, session)
    elif name == "powerpoint":
        convert_with_powerpoint(src, dst, ctx, session)
    elif name == "libreoffice":
        convert_with_libreoffice(src, dst, ctx)
    else:
        raise ConversionError("未知引擎: %s" % name)


def convert_with_engine_chain(src: Path, dst: Path, ctx: Context,
                              session: ComSession,
                              engines: Sequence[str]) -> str:
    if not engines:
        raise ConversionError(
            "当前引擎 %s 不支持 %s 格式" % (ctx.engine, src.suffix.lower())
        )
    errors: List[str] = []
    for name in engines:
        reset_kind = None
        if name in ("word", "wps", "powerpoint"):
            reset_kind = {
                "word": "word",
                "wps": "wps_ppt" if src.suffix.lower() in PPT_EXTS else "wps_word",
                "powerpoint": "ppt",
            }[name]

        for attempt in range(2):
            suffix = "，重试" if attempt else ""
            LOG.info("转换 %s -> %s（引擎: %s%s）", src.name, dst.name, name, suffix)
            try:
                ensure_parent(dst)
                run_engine(name, src, dst, ctx, session)
                if dst.exists() and dst.stat().st_size > 100:
                    return name
                errors.append("%s: 未生成有效 PDF" % name)
                break
            except Exception as exc:  # noqa: BLE001
                LOG.debug("引擎 %s 失败堆栈", name, exc_info=True)
                if dst.exists():
                    try:
                        dst.unlink()
                    except OSError:
                        pass
                if reset_kind and attempt == 0 and is_transient_com_error(exc):
                    LOG.warning("COM 进程异常（%s），重启后重试一次", exc)
                    session.reset(reset_kind)
                    continue
                errors.append("%s: %s" % (name, exc))
                LOG.warning("引擎 %s 转换失败，尝试下一个引擎: %s", name, exc)
                if reset_kind:
                    session.reset(reset_kind)
                break
    raise ConversionError("；".join(errors))


def ole_engine_chains(ctx: Context) -> List[List[str]]:
    if ctx.engine in ("auto", "office"):
        chains = [["word", "wps"], ["powerpoint"]]
        if ctx.engine == "auto":
            chains.append(["libreoffice"])
        return chains
    if ctx.engine == "word":
        return [["word"]]
    if ctx.engine == "wps":
        return [["wps"]]
    if ctx.engine == "powerpoint":
        return [["powerpoint"]]
    if ctx.engine == "libreoffice":
        return [["libreoffice"]]
    raise ConversionError("当前引擎 %s 不支持 OLE 文档" % ctx.engine)
