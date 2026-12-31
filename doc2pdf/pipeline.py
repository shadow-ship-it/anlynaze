# -*- coding: utf-8 -*-
"""LLM 流水线：按原目录结构输出，不拆分类型。"""

import json
import shutil
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from .com import ComSession
from .constants import (
    ENC_EXTS,
    IMAGE_EXTS,
    MAX_ARCHIVE_DEPTH,
    PDF_EXTS,
    PPT_EXTS,
    TEXT_EXTS,
    TIFF_EXTS,
    WORD_EXTS,
    is_archive_name,
)
from .context import Context
from .crypto import decrypt_enc
from .engines.images import convert_bmp_to_png, convert_tiff_pages_to_png
from .engines.registry import (
    convert_with_engine_chain,
    ole_engine_chains,
    ppt_candidates,
    word_candidates,
)
from .errors import ConversionError
from .logging_setup import LOG
from .utils import (
    ensure_parent,
    is_under,
    natural_key,
    pdf_page_count,
    unique_path,
    workspace,
    write_conversion_log,
)
from .format_routing import target_ext_for_real_format


@dataclass
class Artifact:
    source: Path
    output: Path
    kind: str                       # pdf | image | text | enc | other
    engine: str
    member: str = ""
    page: Optional[int] = None
    pages: Optional[int] = None


def _needs_conversion(src: Path, enc_mode: str) -> bool:
    ext = src.suffix.lower()
    if ext in WORD_EXTS or ext in PPT_EXTS or ext in TIFF_EXTS:
        return True
    if ext == ".ole" or ext == ".bmp":
        return True
    if ext in ENC_EXTS and enc_mode == "decrypt":
        return True
    return False


def _process_order(src: Path, enc_mode: str) -> int:
    """透传文件先处理，保证它们优先占用原始文件名。"""
    return 1 if _needs_conversion(src, enc_mode) else 0


def _passthrough_kind(src: Path) -> str:
    ext = src.suffix.lower()
    if ext in PDF_EXTS:
        return "pdf"
    if ext in IMAGE_EXTS:
        return "image"
    if ext in TEXT_EXTS:
        return "text"
    if ext in ENC_EXTS:
        return "enc"
    return "other"


def collect_llm_inputs(paths: Sequence[str], recursive: bool,
                       exclude_root: Optional[Path] = None) -> List[Tuple[Path, Path]]:
    """收集输入，返回 (源文件, 相对父目录)。

    不做扩展名过滤：不符合转换类型的文件也会原样透传。
    """
    result: List[Tuple[Path, Path]] = []
    for raw in paths:
        path = Path(raw).expanduser().resolve()
        if path.is_dir():
            # 只有输出目录位于输入目录内部时才排除它，避免输出目录是输入目录的父级时误伤
            effective_exclude = None
            if (exclude_root is not None
                    and exclude_root.resolve() != path.resolve()
                    and is_under(exclude_root, path)):
                effective_exclude = exclude_root
            pattern = "**/*" if recursive else "*"
            for item in sorted(path.glob(pattern), key=lambda p: natural_key(str(p))):
                if not item.is_file():
                    continue
                if effective_exclude is not None and is_under(item, effective_exclude):
                    continue
                result.append((item, item.relative_to(path).parent))
        elif path.is_file():
            result.append((path, Path(".")))
        else:
            LOG.warning("路径不存在: %s", path)
    return result


class LlmPipeline:
    """面向多模态模型的输入准备流水线。

    发现输入 -> 按真实类型分流 -> 解包/解密 -> 类型转换 -> 输出清单。
    PDF/图片/文本等原样透传到镜像目录；TIFF 逐页 PNG；ZIP 逐文件展开；
    Office 文档转 PDF；`.enc` 默认原样复制。
    """

    def __init__(self, ctx: Context, inputs: Sequence[str],
                 recursive: bool, root: Path):
        self.ctx = ctx
        self.inputs = list(inputs)
        self.recursive = recursive
        self.root = root
        self.session = ComSession()
        self.artifacts: List[Artifact] = []
        self.errors: List[Dict[str, str]] = []
        self.skipped: List[Dict[str, str]] = []
        self._used_targets = set()

    # -- 输出与清单 -----------------------------------------------------
    def _target(self, rel_dir: Path, name: str, src_suffix: str = "") -> Path:
        base = self.root / rel_dir / name
        key = str(base.resolve()).lower()
        if key in self._used_targets and src_suffix:
            base = base.with_name(
                "%s_%s%s" % (base.stem, src_suffix.lstrip(".").lower(), base.suffix)
            )

        candidate = base
        index = 1
        while str(candidate.resolve()).lower() in self._used_targets:
            candidate = base.with_name("%s_%d%s" % (base.stem, index, base.suffix))
            index += 1

        target = unique_path(candidate, self.ctx.overwrite)
        # unique_path 可能因历史文件生成 _1，仍要与本轮已用路径去重
        while str(target.resolve()).lower() in self._used_targets:
            candidate = target.with_name(
                "%s_%d%s" % (target.stem, index, target.suffix)
            )
            index += 1
            target = unique_path(candidate, self.ctx.overwrite)

        self._used_targets.add(str(target.resolve()).lower())
        return target

    def _add(self, origin: Path, member: str, output: Path, kind: str,
             engine: str, page: Optional[int] = None,
             pages: Optional[int] = None) -> None:
        self.artifacts.append(Artifact(
            source=origin, output=output, kind=kind, engine=engine,
            member=member, page=page, pages=pages,
        ))
        LOG.debug("输出 %s: %s", kind, output)

    def add_error(self, origin: Path, exc: Exception, member: str = "") -> None:
        self.errors.append({
            "source": str(origin),
            "member": member,
            "error": str(exc),
        })
        where = "%s!%s" % (origin, member) if member else str(origin)
        LOG.error("失败: %s -> %s", where, exc)
        LOG.debug("失败堆栈", exc_info=True)

    def _write_conversion_log(self) -> None:
        entries: List[str] = []
        for artifact in self.artifacts:
            source = str(artifact.source)
            if artifact.member:
                source = "%s!%s" % (source, artifact.member)
            entries.append("%s --> %s" % (source, artifact.output.resolve()))
        write_conversion_log(self.root / "conversion_log.txt", entries)

    def write_manifest(self) -> None:
        counts = {"pdf": 0, "image": 0, "text": 0, "enc": 0, "other": 0}
        for artifact in self.artifacts:
            counts[artifact.kind] = counts.get(artifact.kind, 0) + 1
        manifest = {
            "mode": "llm",
            "created_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "root": str(self.root),
            "inputs": [str(Path(item).expanduser().resolve()) for item in self.inputs],
            "counts": {
                "pdf": counts.get("pdf", 0),
                "image": counts.get("image", 0),
                "text": counts.get("text", 0),
                "enc": counts.get("enc", 0),
                "other": counts.get("other", 0),
                "errors": len(self.errors),
                "skipped": len(self.skipped),
            },
            "artifacts": [
                {
                    "source": str(artifact.source),
                    "member": artifact.member,
                    "output": str(artifact.output),
                    "relative_output": artifact.output.relative_to(self.root).as_posix(),
                    "kind": artifact.kind,
                    "engine": artifact.engine,
                    "page": artifact.page,
                    "pages": artifact.pages,
                }
                for artifact in self.artifacts
            ],
            "errors": self.errors,
            "skipped": self.skipped,
        }
        path = self.root / "manifest.json"
        path.write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        LOG.info("输出清单: %s", path)

    # -- 主流程 ---------------------------------------------------------
    def run(self) -> int:
        try:
            for raw in self.inputs:
                candidate = Path(raw).expanduser().resolve()
                if candidate.is_dir() and candidate == self.root.resolve():
                    LOG.error("LLM 模式的输出根目录不能与输入目录相同，请使用子目录，"
                              "例如 -o %s", candidate / "llm_output")
                    return 2

            jobs = collect_llm_inputs(self.inputs, self.recursive, self.root)
            if not jobs:
                LOG.error("没有找到可处理的输入文件")
                return 2

            LOG.info("LLM 流水线启动：%d 个顶层输入", len(jobs))
            LOG.info("输出根目录: %s", self.root)
            if self.ctx.dry_run:
                for src, rel_dir in jobs:
                    LOG.info("[计划] %s -> %s/%s", src, self.root, rel_dir)
                return 0

            self.root.mkdir(parents=True, exist_ok=True)
            # 透传优先，保证原始文件名不被转换结果挤占
            jobs.sort(key=lambda item: (
                _process_order(item[0], self.ctx.enc_mode),
                natural_key(item[0].as_posix()),
            ))
            for src, rel_dir in jobs:
                LOG.info("处理输入: %s", src)
                try:
                    self.process(src, rel_dir, 0, src, "")
                except Exception as exc:  # noqa: BLE001
                    self.add_error(src, exc)

            self.write_manifest()
            self._write_conversion_log()
            counts: Dict[str, int] = {}
            for item in self.artifacts:
                counts[item.kind] = counts.get(item.kind, 0) + 1
            LOG.info(
                "流水线结束：PDF %d，图片 %d，文本 %d，加密 %d，其他 %d，错误 %d",
                counts.get("pdf", 0),
                counts.get("image", 0),
                counts.get("text", 0),
                counts.get("enc", 0),
                counts.get("other", 0),
                len(self.errors),
            )
            return 0 if not self.errors else 1
        finally:
            self.session.close()

    # -- 类型分流 -------------------------------------------------------
    def process(self, src: Path, rel_dir: Path, depth: int,
                origin: Path, member: str = "") -> None:
        if depth > MAX_ARCHIVE_DEPTH:
            raise ConversionError("压缩/加密嵌套层级过深（>%d）" % MAX_ARCHIVE_DEPTH)
        ext = src.suffix.lower()
        LOG.debug("分流: %s (ext=%s, member=%s)", src, ext, member)

        if is_archive_name(src.name):
            # doc2pdf 输入不再支持压缩包，遇到时跳过（不展开、不透传）
            LOG.warning("压缩包格式不在 doc2pdf 支持范围内，已跳过: %s", src)
            self.skipped.append({
                "source": str(src),
                "reason": "archive_not_supported",
            })
        elif ext in ENC_EXTS:
            if self.ctx.enc_mode == "copy":
                self._process_enc_copy(src, rel_dir, origin, member)
            else:
                self._process_enc(src, rel_dir, depth, origin, member)
        elif self.ctx.real_format_detection:
            self._process_real_format(src, rel_dir, depth, origin, member)
        else:
            self._dispatch_by_suffix(src, rel_dir, depth, origin, member)

    def _dispatch_by_suffix(self, src: Path, rel_dir: Path, depth: int,
                            origin: Path, member: str) -> None:
        ext = src.suffix.lower()
        if ext in TIFF_EXTS:
            self._process_tiff(src, rel_dir, origin, member)
        elif ext == ".bmp":
            self._process_bmp(src, rel_dir, origin, member)
        elif ext in IMAGE_EXTS or ext in PDF_EXTS or ext in TEXT_EXTS:
            self._process_passthrough(src, rel_dir, origin, member)
        elif ext in WORD_EXTS:
            self._process_office(src, rel_dir, origin, member, is_ppt=False)
        elif ext in PPT_EXTS:
            self._process_office(src, rel_dir, origin, member, is_ppt=True)
        elif ext == ".ole":
            self._process_ole(src, rel_dir, origin, member)
        else:
            # 不符合转换类型的文件也原样透传
            self._process_passthrough(src, rel_dir, origin, member, kind="other")

    def _process_real_format(self, src: Path, rel_dir: Path, depth: int,
                             origin: Path, member: str) -> None:
        from ingestion.detection import get_cached_detection

        det = get_cached_detection(src)
        target_ext = target_ext_for_real_format(det, for_archive=False)
        if not target_ext:
            LOG.warning("真实格式不受支持，已跳过: %s（识别为 %s，%s）",
                        src, det.format, det.content_check)
            self.skipped.append({
                "source": str(src),
                "reason": "unsupported_real_format",
            })
            return
        if det.extension_mismatch:
            LOG.warning("真实格式与后缀不一致，按真实格式路由: %s（%s → %s）",
                        src, det.declared_ext or "无后缀", target_ext)
        if target_ext == src.suffix.lower():
            self._dispatch_by_suffix(src, rel_dir, depth, origin, member)
            return
        with workspace("doc2pdf_real_fmt_", self.ctx.keep_temp) as work:
            staged = work / (src.stem + target_ext)
            shutil.copy2(str(src), str(staged))
            self._dispatch_by_suffix(staged, rel_dir, depth, origin, member)

    def _process_enc_copy(self, src: Path, rel_dir: Path,
                          origin: Path, member: str) -> None:
        target = self._target(rel_dir, src.name, src_suffix=src.suffix)
        ensure_parent(target)
        shutil.copy2(str(src), str(target))
        LOG.info(".enc 暂不处理，原样复制: %s", target.relative_to(self.root))
        self._add(origin, member, target, "enc", "passthrough")

    def _process_enc(self, src: Path, rel_dir: Path, depth: int,
                     origin: Path, member: str) -> None:
        with workspace("doc2pdf_llm_enc_", self.ctx.keep_temp) as work:
            plain, kind = decrypt_enc(src, self.ctx, work)
            suffix_map = {
                ".pdf": ".pdf", ".zip": ".zip", ".docx": ".docx",
                ".pptx": ".pptx", ".tiff": ".tiff", ".tif": ".tif",
                ".ole": ".ole", ".png": ".png", ".jpg": ".jpg",
                ".jpeg": ".jpeg", ".webp": ".webp", ".gif": ".gif",
                ".bmp": ".bmp", ".txt": ".txt",
            }
            if kind not in suffix_map:
                raise ConversionError("解密结果类型无法识别，无法进入流水线")
            payload = work / (src.stem + suffix_map[kind])
            payload.write_bytes(plain)
            self.process(payload, rel_dir, depth + 1, origin, member)

    def _process_tiff(self, src: Path, rel_dir: Path,
                      origin: Path, member: str) -> None:
        out_dir = self.root / rel_dir / src.stem
        pages = convert_tiff_pages_to_png(src, out_dir, self.ctx)
        if not pages:
            raise ConversionError("TIFF 中没有可转换的页面")
        for path, page in pages:
            self._add(origin, member, path, "image", "pillow",
                      page=page, pages=1)

    def _process_bmp(self, src: Path, rel_dir: Path,
                     origin: Path, member: str) -> None:
        target = self._target(rel_dir, src.stem + ".png", src_suffix=src.suffix)
        convert_bmp_to_png(src, target, self.ctx)
        self._add(origin, member, target, "image", "pillow-bmp")

    def _process_passthrough(self, src: Path, rel_dir: Path, origin: Path,
                             member: str, kind: Optional[str] = None) -> None:
        target = self._target(rel_dir, src.name, src_suffix=src.suffix)
        ensure_parent(target)
        shutil.copy2(str(src), str(target))
        pages = None
        if kind == "pdf" or (kind is None and src.suffix.lower() in PDF_EXTS):
            pages = pdf_page_count(target)
        self._add(origin, member, target, kind or _passthrough_kind(src),
                  "passthrough", pages=pages)

    def _process_office(self, src: Path, rel_dir: Path, origin: Path,
                        member: str, is_ppt: bool) -> None:
        target = self._target(rel_dir, src.stem + ".pdf", src_suffix=src.suffix)
        ensure_parent(target)
        if is_ppt:
            engines = ppt_candidates(self.ctx)
        else:
            engines = word_candidates(self.ctx, src.suffix.lower())
        engine = convert_with_engine_chain(
            src, target, self.ctx, self.session, engines
        )
        self._add(origin, member, target, "pdf", engine,
                  pages=pdf_page_count(target))

    def _process_ole(self, src: Path, rel_dir: Path,
                     origin: Path, member: str) -> None:
        target = self._target(rel_dir, src.stem + ".pdf", src_suffix=src.suffix)
        ensure_parent(target)
        errors: List[str] = []
        for engines in ole_engine_chains(self.ctx):
            try:
                engine = convert_with_engine_chain(
                    src, target, self.ctx, self.session, engines
                )
                self._add(origin, member, target, "pdf", engine,
                          pages=pdf_page_count(target))
                return
            except Exception as exc:  # noqa: BLE001
                errors.append(str(exc))
        raise ConversionError("无法识别 OLE 文档类型: %s" % "；".join(errors))
