# -*- coding: utf-8 -*-
"""workflow.py - doc_check -> doc2pdf -> doc2llm 工作流。

把“文档质量检测”“文档预处理”和“PDF 转 Word”串成一条流水线：

1. 运行 doc_check 检测输入，产物落在 ``<outdir>/``：
   ``ok/ issues/ unsupported/ zipfile/`` 以及 ``inspection_report.json``。
2. 把问题文件抽取到一个与 ``issues/`` 同级的新目录
   ``<outdir>/doc2pdf_input/``，作为 doc2pdf 的输入，并保持相对路径：
   - ``issues/`` 下的问题文件（不含压缩包本体）按原相对层级复制；
   - 压缩包内的问题成员依据 ``inspection_report.json`` 与 ``zipfile/``
     解压目录定位，复制到 ``<压缩包相对路径>/<成员相对路径>``。
3. 以 ``doc2pdf_input/`` 为输入运行 doc2pdf（``--mode llm``），
   输出到 ``<outdir>/doc2pdf_output/``。jpg/png 等图片不进入
   ``doc2pdf_input/``，而是直接复制到 ``doc2pdf_output/`` 并记录在
   ``direct_images.json``，跳过 doc2pdf 阶段。
4. 以 ``doc2pdf_output/`` 为输入运行 doc2llm：其中的 PDF 与图片转成 Word
   （输出到 ``<outdir>/doc2llm_output/word/``），Excel 工作簿执行清理
   （输出到 ``<outdir>/doc2llm_output/excel/``），运行产物在
   ``<outdir>/doc2llm_work/``。其他原样复制的文件会被忽略。
5. 每完成一步，把结果回填到 ``<outdir>/inspection_report.xlsx`` 的
   “有问题的”工作表：按“源文件”匹配问题行，追加
   ``doc2pdf状态/输出/错误`` 与 ``doc2llm状态/输出/错误`` 列
   （doc2llm 列同时覆盖 PDF 转 Word 与 Excel 清理）。
6. 生成 ``<outdir>/final_output/``：按 doc_check 看到的原始目录结构整理。
   正常/不支持的文件原样复制；问题文件放入处理结果（Word/PDF/清理后的
   Excel/图片等，失败时回退原件）；有问题的压缩包展开为
   ``<压缩包名>/<成员路径>``，正常的压缩包整体复制。三个工作表的
   ``最终路径`` 列记录每个源文件的最终位置。

使用 ``--resume`` 时读取 ``<outdir>/workflow_state.json`` 断点续跑：
输入指纹未变则跳过 doc_check，doc2pdf 只转换失败/未完成的文件，
doc2llm 自动带 ``--resume`` 复用页级 JSON，最后重建 ``final_output/``。
状态文件默认也会写入，供下次 ``--resume`` 使用。

doc2pdf 已不再把 zip 等压缩包视为输入类型，压缩包中的问题文件会在第 2 步
被展开抽取，因此新输入目录里不会残留压缩包。
"""

import argparse
import hashlib
import json
import logging
import multiprocessing
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import doc_check
from doc2pdf.constants import is_archive_name
from doc2llm.formats import IMAGE_SUFFIXES as DIRECT_IMAGE_SUFFIXES
from ingestion.detection import real_format_detection_enabled
from file_parser import (
    PdfSolverConfig,
    process_docx,
    process_pdf,
)
from file_parser._env import EnvLookup, parse_bool
from file_parser.docx import DocxSolverConfig
from file_parser.errors import ConfigError
from file_parser.model_client import create_doc2llm_model_client

APP_NAME = "workflow"
DEFAULT_OUTDIR = "workflow_output"
INPUT_DIR_NAME = "doc2pdf_input"
PDF_OUT_NAME = "doc2pdf_output"
LLM_OUT_NAME = "doc2llm_output"
LLM_WORK_NAME = "doc2llm_work"
DOCX_SOLVER_OUT_NAME = "docx_solver_output"
PDF_VERSION_OUT_NAME = "pdf_version_chain_output"
PDF_SOLVER_OUT_NAME = PDF_VERSION_OUT_NAME
FINAL_DIR_NAME = "final_output"
STATE_NAME = "workflow_state.json"
RESUME_INPUT_NAME = ".workflow_resume_input"
RESUME_OUTPUT_NAME = ".workflow_resume_output"
DIRECT_IMAGE_MANIFEST_NAME = "direct_images.json"
STATE_VERSION = 1

REPORT_XLSX_NAME = "inspection_report.xlsx"
ISSUES_SHEET = doc_check.REPORT_SHEETS[0][0]
ISSUE_METRICS_SHEET = "问题统计"
DOC2PDF_COLUMNS = ("doc2pdf状态", "doc2pdf输出", "doc2pdf错误")
DOC2PDF_IMAGE_STATUS = "跳过（图片直通）"
DOC2LLM_COLUMNS = ("doc2llm状态", "doc2llm输出", "doc2llm错误")
FINAL_COLUMN = "最终路径"
DOCX_ROUTE_LABEL = "docx版本链"
PDF_ROUTE_LABEL = "pdf版本链"
DOCX_SOLVER_COLUMNS = (
    "处理路线", "执行趟", "最终版本", "剩余问题数", "复检结果",
    "跳过/不处理原因",
)
PDF_SOLVER_COLUMNS = DOCX_SOLVER_COLUMNS + ("路线",)
_ROUTINE_SKIP_REASON = "能力位未启用或当前版本无对应问题"

# (Checks 字段名, doc_check 的 --no-xxx 参数)
CHECK_TOGGLES = (
    ("heading", "no-heading"),
    ("image", "no-image"),
    ("table", "no-table"),
    ("table_nested", "no-table-nested"),
    ("table_cross_page", "no-table-cross-page"),
    ("table_unruled", "no-table-unruled"),
    ("scanned", "no-scanned"),
    ("landscape", "no-landscape"),
    ("excel_header", "no-excel-header"),
    ("excel_merged", "no-excel-merged"),
    ("ppt", "no-ppt"),
)
CHECK_OPT_IN_TOGGLES = (
    ("table_exists", "table-exists"),
    ("heading_rule_inference", "heading-rule-inference"),
    ("real_format_detection", "real-format-detection"),
)

CATEGORY_LABELS = {
    "heading_as_body": "标题被标成正文",
    "nested_table": "嵌套表格",
    "cross_page_table": "跨页表格",
    "table_exists": "存在表格",
    "unruled_table": "无框线表格",
    "word_images": "Word 图片",
    "pdf_images": "PDF 图片",
    "image_file": "图片文件",
    "ppt_file": "PPT 文件",
    "scanned_pdf": "PDF 扫描件",
    "landscape_pdf": "PDF 横版页面",
    "merged_cells": "Excel 合并单元格",
    "header_not_first_row": "Excel 表头不在首行",
}

LOG = logging.getLogger(APP_NAME)


# ---------------------------------------------------------------------------
# 相对路径处理
# ---------------------------------------------------------------------------
def _rel_parts(value: str) -> List[str]:
    """把相对路径（兼容 / 与 \\）拆成安全的路径片段。

    出现 `..`、盘符、Windows 设备名、NTFS 备用数据流或非法字符时返回空
    列表，避免报告里的相对路径被用来跳出输出目录。
    """
    value = value or ""
    if value.startswith(("/", "\\")) or re.match(r"^[A-Za-z]:", value):
        return []
    parts: List[str] = []
    for part in re.split(r"[\\/]+", value):
        if part in ("", "."):
            continue
        if part == ".." or not doc_check._is_safe_name_component(part):
            return []
        parts.append(part)
    return parts


def _place(src: Path, parts: Sequence[str], dest: Path, used: set) -> Path:
    target = _free_target(dest.joinpath(*parts), used)
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(src), str(target))
    used.add(_norm_key(target))
    return target


def _report_input_index(report: dict) -> Dict[str, Path]:
    """把报告中的相对路径映射到原始源文件，供各步骤复用。"""
    original_by_rel: Dict[str, Path] = {}

    def index_node(node: dict, prefix: List[str]) -> None:
        parts = prefix + _rel_parts(node.get("relative", ""))
        source = node.get("source")
        if parts and source:
            original_by_rel.setdefault("/".join(parts), Path(str(source)))
        for member in node.get("members") or []:
            index_node(member, parts)

    for top in report.get("files") or []:
        index_node(top, [])
    return original_by_rel


def _is_direct_image(name: Any) -> bool:
    return Path(str(name or "")).suffix.lower() in DIRECT_IMAGE_SUFFIXES


def prepare_input_dir(issues_dir: Path, report_path: Path,
                      dest: Path,
                      index: Optional[Dict[str, Path]] = None,
                      skip_docx: bool = False,
                      skip_pdf: bool = False,
                      skip_images: bool = False) -> Tuple[int, int]:
    """组装 doc2pdf 输入目录，返回 (issues 顶层问题文件数, 压缩包内问题成员数)。

    ``index`` 不为空时填充 ``输入相对路径 -> 报告中的源文件``，用于后续把
    doc2pdf / doc2llm 结果写回检测报告。
    ``skip_docx`` 为真时排除问题 .docx（交给 DOCX 版本链分支处理）。
    ``skip_pdf`` 为真时排除问题 .pdf（交给 PDF 版本链分支处理）。
    ``skip_images`` 为真时排除 jpg/png 等图片（直接交给 doc2llm，不经过
    doc2pdf），但仍把图片登记到 ``index``，供后续回填和最终目录整理。
    """
    dest.mkdir(parents=True, exist_ok=True)
    used: set = set()

    report = json.loads(report_path.read_text(encoding="utf-8"))
    # 输入相对路径 -> 报告中该文件的“源文件”（顶层为原件，压缩包成员为解压路径）
    original_by_rel = _report_input_index(report)

    def place(src: Path, parts: Sequence[str]) -> Path:
        target = _place(src, parts, dest, used)
        if index is not None:
            rel = target.relative_to(dest).as_posix()
            index[rel] = original_by_rel.get(rel, src)
        return target

    # 1) issues/ 下的非压缩包问题文件：直接按相对层级复制
    top_files = 0
    if issues_dir.is_dir():
        candidates = sorted(
            (item for item in issues_dir.rglob("*") if item.is_file()),
            key=lambda item: doc_check.natural_key(str(item)),
        )
        for item in candidates:
            if is_archive_name(item.name):
                continue
            suffix = item.suffix.lower()
            if skip_docx and suffix == ".docx":
                continue
            if skip_pdf and suffix == ".pdf":
                continue
            if skip_images and _is_direct_image(item.name):
                if index is not None:
                    rel = item.relative_to(issues_dir).as_posix()
                    index[rel] = original_by_rel.get(rel, item)
                continue
            place(item, item.relative_to(issues_dir).parts)
            top_files += 1

    # 2) 压缩包内的问题成员：依据报告定位 zipfile/ 中的解压文件
    member_files = 0

    def walk(node: dict, prefix: List[str]) -> None:
        nonlocal member_files
        for member in node.get("members") or []:
            member_parts = _rel_parts(member.get("relative", ""))
            if not member_parts:
                continue
            parts = prefix + member_parts
            src = member.get("source") or member.get("extracted") or ""
            nested_archive = (member.get("kind") == "archive"
                              or (bool(src) and is_archive_name(Path(src).name)))
            if nested_archive:
                # 压缩包本身不作为输入，继续向下找其中的问题文件
                walk(member, parts)
                continue
            if member.get("status") != doc_check.STATUS_ISSUES:
                continue
            member_suffix = Path(
                str(member.get("source") or "")
                or str(member.get("relative") or "")
            ).suffix.lower()
            if skip_docx and member_suffix == ".docx":
                continue
            if skip_pdf and member_suffix == ".pdf":
                continue
            if skip_images and _is_direct_image(
                    src or member.get("relative") or ""):
                src_path = Path(src)
                if not src_path.is_file():
                    LOG.warning("压缩包问题成员已不存在，跳过: %s", src)
                    continue
                if index is not None:
                    rel = "/".join(parts)
                    index[rel] = original_by_rel.get(rel, src_path)
                continue
            src_path = Path(src)
            if not src_path.is_file():
                LOG.warning("压缩包问题成员已不存在，跳过: %s", src)
                continue
            place(src_path, parts)
            member_files += 1

    for top in report.get("files") or []:
        if top.get("members"):
            walk(top, _rel_parts(top.get("relative", "")))

    return top_files, member_files


# ---------------------------------------------------------------------------
# 执行结果回填到 doc_check 的 xlsx（有问题的 sheet）
# ---------------------------------------------------------------------------
def _norm_key(value) -> str:
    return os.path.normcase(os.path.abspath(str(value)))


def _read_json(path: Path) -> Optional[dict]:
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        LOG.warning("读取结果清单失败 %s: %s", path, exc)
        return None


# ---------------------------------------------------------------------------
# 断点续跑：状态文件与输入指纹
# ---------------------------------------------------------------------------
def _now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _file_signature(path: Path) -> Dict[str, int]:
    try:
        stat = Path(path).stat()
    except OSError:
        return {"size": -1, "mtime_ns": -1}
    return {"size": int(stat.st_size), "mtime_ns": int(stat.st_mtime_ns)}


def _hash_payload(payload: Any) -> str:
    data = json.dumps(payload, ensure_ascii=False, sort_keys=True,
                      separators=(",", ":"))
    return hashlib.sha256(data.encode("utf-8")).hexdigest()


def _write_json_atomic(path: Path, payload: Any) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                   encoding="utf-8")
    os.replace(str(tmp), str(path))


def _new_state() -> Dict[str, Any]:
    return {
        "version": STATE_VERSION,
        "doc_check": {},
        "doc2pdf": {"settings": "", "files": {}},
        "doc2llm": {},
        "final": {},
    }


def load_state(path: Path, resume: bool) -> Dict[str, Any]:
    """读取断点状态；未启用续跑或状态不兼容时返回空状态。"""
    state = _new_state()
    if not resume:
        return state
    data = _read_json(Path(path))
    if not isinstance(data, dict):
        return state
    if data.get("version") != STATE_VERSION:
        LOG.warning("忽略不兼容的工作流状态文件: %s", path)
        return state
    for key in (
        "doc_check", "doc2llm", "final", "docx_solvers",
        "pdf_version_chain", "pdf_solvers",
    ):
        value = data.get(key)
        if isinstance(value, dict):
            state[key] = value
    if "pdf_solvers" in state and "pdf_version_chain" not in state:
        state["pdf_version_chain"] = state["pdf_solvers"]
    doc2pdf = data.get("doc2pdf")
    if isinstance(doc2pdf, dict):
        state["doc2pdf"]["settings"] = str(doc2pdf.get("settings") or "")
        files = doc2pdf.get("files")
        if isinstance(files, dict):
            state["doc2pdf"]["files"] = files
    return state


def _save_state(path: Path, state: Dict[str, Any]) -> None:
    state["version"] = STATE_VERSION
    state["updated_at"] = _now()
    _write_json_atomic(Path(path), state)


def _inputs_fingerprint(inputs: Sequence[str], recursive: bool,
                        exclude_root: Optional[Path],
                        flags: Dict[str, Any]) -> str:
    jobs = doc_check.collect_inputs(list(inputs), recursive, exclude_root)
    files = sorted(
        ([str(src.resolve()).lower(), _file_signature(src)] for src, _ in jobs),
        key=lambda item: item[0],
    )
    return _hash_payload({
        "files": files,
        "recursive": bool(recursive),
        "flags": flags,
    })


def _doc2pdf_settings(args: argparse.Namespace) -> Dict[str, Any]:
    password = getattr(args, "password", None) or ""
    return {
        "engine": getattr(args, "engine", "") or "",
        "password_sha256": hashlib.sha256(
            password.encode("utf-8")).hexdigest(),
        "real_format_detection": _real_format_detection_setting(args),
    }


def _doc2pdf_file_fingerprint(path: Path, settings: Dict[str, Any]) -> str:
    return _hash_payload({
        "signature": _file_signature(path),
        "settings": settings,
    })


def _relative_source(source: Any, root: Path) -> Optional[str]:
    try:
        return Path(str(source)).resolve().relative_to(
            Path(root).resolve()).as_posix()
    except (OSError, ValueError):
        return None


def _pending_doc2pdf(input_dir: Path, pdf_out: Path, state: Dict[str, Any],
                     settings: Dict[str, Any]) -> List[Tuple[str, Path]]:
    manifest_exists = (Path(pdf_out) / "manifest.json").is_file()
    entries = (state.get("doc2pdf", {}).get("files") or {}) if manifest_exists else {}
    pending: List[Tuple[str, Path]] = []
    for item in sorted(input_dir.rglob("*"),
                       key=lambda path: doc_check.natural_key(str(path))):
        if not item.is_file():
            continue
        rel = item.relative_to(input_dir).as_posix()
        entry = entries.get(rel) or {}
        outputs = [str(value) for value in entry.get("outputs") or []]
        reusable = (entry.get("status") == "skipped"
                    or (entry.get("status") == "done" and bool(outputs)))
        if (reusable
                and entry.get("fingerprint")
                == _doc2pdf_file_fingerprint(item, settings)
                and all((Path(pdf_out) / out).is_file() for out in outputs)):
            continue
        pending.append((rel, item))
    return pending


def _prepare_resume_input(pending: Sequence[Tuple[str, Path]],
                          staging: Path) -> Path:
    """按原相对层级为待处理文件建立续跑输入目录（优先硬链接）。"""
    if staging.exists():
        shutil.rmtree(staging, ignore_errors=True)
    staging.mkdir(parents=True)
    for rel, src in pending:
        target = staging / Path(rel)
        target.parent.mkdir(parents=True, exist_ok=True)
        try:
            os.link(str(src), str(target))
        except OSError:
            shutil.copy2(str(src), str(target))
    return staging


def _write_manifest_log(pdf_out: Path, artifacts: Sequence[dict]) -> None:
    lines = []
    for item in artifacts:
        output = str(item.get("relative_output") or "")
        if output:
            lines.append("%s --> %s" % (
                item.get("source") or "", Path(pdf_out) / output))
    (Path(pdf_out) / "conversion_log.txt").write_text(
        "\n".join(lines) + ("\n" if lines else ""), encoding="utf-8")


def _unique_relative_output(rel: str, reserved: set) -> str:
    path = Path(rel)
    for index in range(1, 10000):
        candidate = path.with_name(
            "%s_%d%s" % (path.stem, index, path.suffix)).as_posix()
        if candidate not in reserved:
            return candidate
    raise RuntimeError("无法为续跑输出生成唯一文件名: %s" % rel)


def _move_resume_outputs(
    pdf_out: Path, staging_out: Path, artifacts: Sequence[dict],
    claimed: set,
) -> List[dict]:
    """把续跑批次的输出移入正式目录，避免覆盖已完成文件的同名产物。"""
    staging_root = Path(staging_out).resolve()
    used = set(claimed)
    moved: List[dict] = []
    for raw in artifacts:
        item = dict(raw)
        rel_out = _posix(item.get("relative_output"))
        if not rel_out:
            moved.append(item)
            continue
        source = staging_root / Path(rel_out)
        if not source.is_file():
            LOG.warning("续跑输出缺失，已跳过: %s", source)
            continue
        target_rel = rel_out
        if target_rel in claimed or target_rel in used:
            target_rel = _unique_relative_output(rel_out, claimed | used)
        target = Path(pdf_out) / Path(target_rel)
        target.parent.mkdir(parents=True, exist_ok=True)
        try:
            os.replace(str(source), str(target))
        except OSError:
            shutil.move(str(source), str(target))
        item["relative_output"] = target_rel
        item["output"] = str(target)
        used.add(target_rel)
        moved.append(item)
    return moved


def _merge_doc2pdf_manifest(pdf_out: Path, old_manifest: Optional[dict],
                            staging_in: Path, input_dir: Path,
                            staging_out: Path) -> None:
    """把续跑批次的清单与历史清单合并，源路径改写回正式输入目录。"""
    new_manifest = _read_json(Path(staging_out) / "manifest.json")
    if new_manifest is None:
        LOG.warning("续跑批次未生成输出清单，保留上次 doc2pdf 结果")
        return
    input_root = Path(input_dir).resolve()
    staging_root = Path(staging_in).resolve()
    replaced = set()

    def rewrite(items: Sequence[dict]) -> List[dict]:
        result: List[dict] = []
        for raw in items:
            item = dict(raw)
            source = str(item.get("source") or "")
            rel = _relative_source(source, staging_root)
            if rel is not None:
                replaced.add(rel)
                item["source"] = str(input_root / Path(rel))
            result.append(item)
        return result

    new_artifacts = rewrite(new_manifest.get("artifacts") or [])
    new_errors = rewrite(new_manifest.get("errors") or [])
    new_skipped = rewrite(new_manifest.get("skipped") or [])

    old = old_manifest or {}
    artifacts: List[dict] = []
    claimed = set()
    for item in old.get("artifacts") or []:
        if _relative_source(item.get("source", ""), input_root) in replaced:
            continue
        artifacts.append(item)
        rel_out = _posix(item.get("relative_output"))
        if rel_out:
            claimed.add(rel_out)
    errors = [
        item for item in old.get("errors") or []
        if _relative_source(item.get("source", ""), input_root) not in replaced
    ]
    skipped = [
        item for item in old.get("skipped") or []
        if _relative_source(item.get("source", ""), input_root) not in replaced
    ]

    artifacts.extend(_move_resume_outputs(
        pdf_out, staging_out, new_artifacts, claimed))
    errors.extend(new_errors)
    skipped.extend(new_skipped)

    counts: Dict[str, int] = {"pdf": 0, "image": 0, "text": 0, "enc": 0,
                              "other": 0}
    for item in artifacts:
        kind = str(item.get("kind") or "other")
        counts[kind] = counts.get(kind, 0) + 1
    counts["errors"] = len(errors)
    counts["skipped"] = len(skipped)
    merged = {
        "mode": "llm",
        "created_at": _now(),
        "root": str(Path(pdf_out).resolve()),
        "inputs": [str(input_root)],
        "counts": counts,
        "artifacts": artifacts,
        "errors": errors,
        "skipped": skipped,
    }
    _write_json_atomic(Path(pdf_out) / "manifest.json", merged)
    _write_manifest_log(pdf_out, artifacts)


def _record_doc2pdf_state(state: Dict[str, Any], input_dir: Path,
                          pdf_out: Path, settings: Dict[str, Any]) -> None:
    """依据 manifest 重建 doc2pdf 每文件状态，供下次续跑判断。"""
    manifest = _read_json(Path(pdf_out) / "manifest.json") or {}
    input_root = Path(input_dir).resolve()
    by_rel: Dict[str, Dict[str, Any]] = {}

    def entry(rel: str) -> Dict[str, Any]:
        return by_rel.setdefault(
            rel, {"status": "failed", "outputs": [], "error": ""})

    for artifact in manifest.get("artifacts") or []:
        rel = _relative_source(artifact.get("source", ""), input_root)
        if rel is None:
            continue
        data = entry(rel)
        output = str(artifact.get("relative_output") or "")
        if output:
            data["outputs"].append(output)
        data["status"] = "done"
        data["error"] = ""
    for error in manifest.get("errors") or []:
        rel = _relative_source(error.get("source", ""), input_root)
        if rel is None:
            continue
        data = entry(rel)
        data["status"] = "failed"
        data["error"] = str(error.get("error") or "doc2pdf 处理失败")
    for skipped_item in manifest.get("skipped") or []:
        rel = _relative_source(skipped_item.get("source", ""), input_root)
        if rel is None:
            continue
        data = entry(rel)
        data["status"] = "skipped"
        data["error"] = str(skipped_item.get("reason") or "")

    files: Dict[str, Dict[str, Any]] = {}
    for item in sorted(input_dir.rglob("*"),
                       key=lambda path: doc_check.natural_key(str(path))):
        if not item.is_file():
            continue
        rel = item.relative_to(input_dir).as_posix()
        data = by_rel.get(rel)
        if data is None:
            data = {"status": "failed", "outputs": [],
                    "error": "doc2pdf 未返回该文件的结果"}
        data = dict(data)
        data["fingerprint"] = _doc2pdf_file_fingerprint(item, settings)
        files[rel] = data
    state["doc2pdf"] = {
        "settings": _hash_payload(settings),
        "files": files,
    }


def _doc2llm_complete(pdf_out: Path, llm_work: Path,
                      llm_out: Optional[Path]) -> bool:
    """检查 doc2llm 是否为当前全部 PDF/Excel 产出了可用结果。"""
    try:
        from doc2llm.unified import discover_inputs
        pdfs, workbooks = discover_inputs(Path(pdf_out), recursive=True)
    except Exception:  # noqa: BLE001
        return False
    if not pdfs and not workbooks:
        return True
    summary = _read_json(Path(llm_work) / "batch_summary.json")
    if summary is None:
        return False
    root = Path(pdf_out).resolve()

    def has_output(value: Any) -> bool:
        if not value:
            return False
        path = Path(str(value))
        if not path.is_absolute() and llm_out is not None:
            path = Path(llm_out) / path
        return path.is_file()

    done_pdf = set()
    for item in summary.get("items") or []:
        if item.get("status") != "ok" or not has_output(item.get("docx")):
            continue
        for rel in _summary_member_rels(item):
            done_pdf.add(rel)
    done_excel = set()
    for item in summary.get("excel_items") or []:
        rel = _posix(item.get("source"))
        if rel and item.get("status") == "ok" and has_output(item.get("output")):
            done_excel.add(rel)

    pdf_rels = set()
    for path in pdfs:
        rel = _relative_source(path, root)
        if rel:
            pdf_rels.add(rel)
    book_rels = set()
    for path in workbooks:
        rel = _relative_source(path, root)
        if rel:
            book_rels.add(rel)
    return pdf_rels <= done_pdf and book_rels <= done_excel


def _open_report_workbook(path: Path):
    if not path.is_file():
        LOG.info("未找到 xlsx 检测报告，跳过结果回填: %s", path)
        return None
    try:
        from openpyxl import load_workbook
    except ImportError:
        LOG.warning("未安装 openpyxl，跳过结果回填: %s", path)
        return None
    try:
        return load_workbook(str(path))
    except Exception as exc:  # noqa: BLE001
        LOG.warning("打开 xlsx 检测报告失败: %s（%s）", path, exc)
        return None


def _open_issues_sheet(path: Path):
    workbook = _open_report_workbook(path)
    if workbook is None:
        return None, None
    if ISSUES_SHEET not in workbook.sheetnames:
        workbook.close()
        LOG.warning("xlsx 检测报告缺少工作表 %s: %s", ISSUES_SHEET, path)
        return None, None
    return workbook, workbook[ISSUES_SHEET]


def _header_map(ws) -> Dict[str, int]:
    headers: Dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(1, col).value
        if isinstance(value, str):
            name = value.strip()
            if name and name not in headers:
                headers[name] = col
    return headers


def _ensure_columns(ws, headers: Dict[str, int],
                    names: Sequence[str],
                    widths: Dict[str, int]) -> bool:
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    added = False
    for name in names:
        if name in headers:
            continue
        col = ws.max_column + 1
        cell = ws.cell(1, col, name)
        cell.font = Font(bold=True)
        ws.column_dimensions[get_column_letter(col)].width = widths.get(name, 16)
        headers[name] = col
        added = True
    return added


def _default_status(ws, col: int, value: str = "未处理") -> None:
    for row in range(2, ws.max_row + 1):
        ws.cell(row, col, value)


def _rows_by_source(ws, headers: Dict[str, int]) -> Dict[str, List[int]]:
    col = headers.get("源文件")
    rows: Dict[str, List[int]] = {}
    if col is None:
        return rows
    for row in range(2, ws.max_row + 1):
        value = ws.cell(row, col).value
        if value:
            rows.setdefault(_norm_key(value), []).append(row)
    return rows


def _save_workbook(workbook, path: Path) -> None:
    try:
        workbook.save(str(path))
    except Exception as exc:  # noqa: BLE001 - 报告写入失败不应中断流水线
        LOG.warning("写入 xlsx 检测报告失败（文件可能被占用）%s: %s", path, exc)
    finally:
        try:
            workbook.close()
        except Exception:  # noqa: BLE001
            pass


def _manifest_relative_outputs(pdf_out: Path) -> set:
    manifest = _read_json(Path(pdf_out) / "manifest.json") or {}
    outputs = set()
    for artifact in manifest.get("artifacts") or []:
        rel = _posix(artifact.get("relative_output")).strip("/")
        if rel:
            outputs.add(rel)
    return outputs


def _summary_member_rels(item: dict) -> List[str]:
    """返回 doc2llm 汇总项覆盖的所有输入相对路径（合并图片组含全部成员）。"""
    rels: List[str] = []
    raw_members = item.get("members")
    if isinstance(raw_members, list):
        for value in raw_members:
            rel = _posix(value).strip("/")
            if rel and rel not in rels:
                rels.append(rel)
    source = _posix(item.get("source")).strip("/")
    if source and source not in rels:
        rels.insert(0, source)
    return rels


def _direct_image_inputs(input_index: Dict[str, Path]) -> Dict[str, Path]:
    images: Dict[str, Path] = {}
    for rel, source in (input_index or {}).items():
        rel_posix = _posix(rel).lstrip("/")
        if rel_posix and _is_direct_image(rel_posix):
            images[rel_posix] = Path(source)
    return images


def _read_direct_image_manifest(pdf_out: Path) -> Optional[Dict[str, Path]]:
    data = _read_json(Path(pdf_out) / DIRECT_IMAGE_MANIFEST_NAME)
    if not isinstance(data, dict) or not isinstance(data.get("images"), list):
        return None
    images: Dict[str, Path] = {}
    for item in data.get("images") or []:
        if not isinstance(item, dict):
            continue
        rel = _posix(item.get("relative")).strip("/")
        source = item.get("source")
        if rel and source:
            images[rel] = Path(str(source))
    return images


def _load_direct_images(pdf_out: Path,
                        input_index: Dict[str, Path],
                        input_dir: Optional[Path] = None) -> Dict[str, Path]:
    """读取已直通到 doc2llm 输入目录的图片映射，旧产物回退到索引。"""
    staged = _read_direct_image_manifest(pdf_out)
    if staged is not None:
        return staged
    images = _direct_image_inputs(input_index)
    if input_dir is not None:
        # 旧流程中图片可能确实进入了 doc2pdf_input 并被转换，不能当成直通图片。
        input_root = Path(input_dir)
        images = {
            rel: source for rel, source in images.items()
            if not (input_root / Path(*_rel_parts(rel))).exists()
        }
    return images


def _stage_direct_images(images: Dict[str, Path], pdf_out: Path,
                         reserved: Optional[set] = None) -> Dict[str, Path]:
    """把图片直接复制到 doc2llm 输入根目录并记录映射。

    图片不经过 doc2pdf，直接以原相对路径出现在 doc2llm 输入目录中；
    若与 doc2pdf 产物同名则追加序号避免覆盖。重新执行时会清理上次直通
    的残留文件，避免已被检测报告移除的旧图片继续进入 doc2llm。
    """
    pdf_out = Path(pdf_out)
    old_images = _read_direct_image_manifest(pdf_out)
    if not images and old_images is None:
        return {}

    reserved = set(reserved or ())
    used: set = set()
    staged: Dict[str, Path] = {}
    old_images = old_images or {}
    source_paths = set()
    for value in images.values():
        try:
            source_paths.add(Path(value).resolve())
        except OSError:
            pass
    pdf_out.mkdir(parents=True, exist_ok=True)

    for rel in sorted(images, key=doc_check.natural_key):
        parts = _rel_parts(rel)
        if not parts:
            LOG.warning("直通图片路径不安全，已跳过: %s", rel)
            continue
        source = Path(images[rel])
        if not source.is_file():
            LOG.warning("直通图片已不存在，跳过: %s", source)
            continue
        rel_safe = "/".join(parts)
        if rel_safe in reserved or rel_safe in used:
            target_rel = _unique_relative_output(rel_safe, reserved | used)
        else:
            target_rel = rel_safe
        target = pdf_out / Path(target_rel)
        target.parent.mkdir(parents=True, exist_ok=True)
        try:
            if not (target.exists()
                    and target.resolve() == source.resolve()):
                shutil.copy2(str(source), str(target))
        except OSError as exc:
            LOG.warning("复制直通图片失败 %s -> %s: %s",
                        source, target, exc)
            continue
        staged[target_rel] = source
        used.add(target_rel)

    # 清理上次记录、本次已不再需要的直通图片与映射文件。
    for rel in old_images:
        if rel in staged:
            continue
        parts = _rel_parts(rel)
        if not parts:
            continue
        stale = pdf_out / Path(*parts)
        try:
            if stale.resolve() in source_paths:
                continue
        except OSError:
            pass
        if stale.is_file():
            try:
                stale.unlink()
            except OSError as exc:
                LOG.warning("清理旧直通图片失败 %s: %s", stale, exc)

    manifest_path = pdf_out / DIRECT_IMAGE_MANIFEST_NAME
    if staged:
        _write_json_atomic(
            manifest_path,
            {"images": [
                {"relative": rel, "source": str(source)}
                for rel, source in sorted(staged.items())
            ]},
        )
    elif manifest_path.is_file():
        try:
            manifest_path.unlink()
        except OSError as exc:
            LOG.warning("清理直通图片清单失败 %s: %s", manifest_path, exc)
    return staged


def _sync_direct_images(images: Dict[str, Path], pdf_out: Path) -> Dict[str, Path]:
    """有直通图片或存在旧清单时同步 doc2llm 输入目录。"""
    if images or _read_direct_image_manifest(pdf_out) is not None:
        return _stage_direct_images(
            images, pdf_out, _manifest_relative_outputs(pdf_out))
    return {}


def record_doc2pdf_results(xlsx_path: Path, pdf_out: Path, input_dir: Path,
                           input_index: Dict[str, Path]) -> Dict[str, Path]:
    """把 doc2pdf 结果写入问题行。

    返回 ``输出相对路径 -> 源文件``，仅包含 doc2llm 可处理的 PDF 与
    Excel（.xlsx/.xlsm）输出，供第三步关联结果。
    """
    output_map: Dict[str, Path] = {}
    workbook, ws = _open_issues_sheet(xlsx_path)
    if ws is None:
        return output_map

    headers = _header_map(ws)
    widths = {"doc2pdf状态": 12, "doc2pdf输出": 46, "doc2pdf错误": 46}
    if _ensure_columns(ws, headers, DOC2PDF_COLUMNS, widths):
        _default_status(ws, headers["doc2pdf状态"])

    row_map = _rows_by_source(ws, headers)
    status_col = headers["doc2pdf状态"]
    out_col = headers["doc2pdf输出"]
    err_col = headers["doc2pdf错误"]
    manifest = _read_json(pdf_out / "manifest.json")
    if manifest is not None:
        input_root = Path(input_dir).resolve()

        def resolve_source(src: str) -> Tuple[Optional[str], Optional[Path]]:
            try:
                rel = Path(src).resolve().relative_to(input_root).as_posix()
            except (OSError, ValueError):
                return None, None
            original = input_index.get(rel)
            if original is None:
                return None, None
            return _norm_key(original), original

        outputs: Dict[str, List[str]] = {}
        for artifact in manifest.get("artifacts") or []:
            key, original = resolve_source(artifact.get("source", ""))
            if key is None:
                continue
            relative_output = artifact.get("relative_output")
            outputs.setdefault(key, []).append(str(relative_output or ""))
            if relative_output:
                suffix = Path(str(relative_output)).suffix.lower()
                if artifact.get("kind") == "pdf" or suffix in (".xlsx", ".xlsm"):
                    output_map[str(relative_output)] = original

        for key, values in outputs.items():
            label = "；".join(value for value in values if value)
            for row in row_map.get(key, []):
                ws.cell(row, status_col, "成功")
                ws.cell(row, out_col, label)
                ws.cell(row, err_col, "")

        for error in manifest.get("errors") or []:
            key, _ = resolve_source(error.get("source", ""))
            if key is None:
                continue
            for row in row_map.get(key, []):
                ws.cell(row, status_col, "失败")
                ws.cell(row, out_col, "")
                ws.cell(row, err_col, str(error.get("error") or ""))

    # 图片直通 doc2llm，不经过 doc2pdf：报告里标记为跳过，并加入输出映射。
    for rel, original in _load_direct_images(
            pdf_out, input_index, input_dir).items():
        key = _norm_key(original)
        for row in row_map.get(key, []):
            ws.cell(row, status_col, DOC2PDF_IMAGE_STATUS)
            ws.cell(row, out_col, "")
            ws.cell(row, err_col, "")
        output_map[rel] = original

    _save_workbook(workbook, xlsx_path)
    return output_map


def _display_output(value, base: Optional[Path]) -> str:
    """输出路径尽量转成相对 doc2llm 输出根目录的形式。"""
    if not value:
        return ""
    if base is not None:
        try:
            return Path(str(value)).resolve().relative_to(
                Path(base).resolve()).as_posix()
        except (OSError, ValueError):
            pass
    return str(value)


def record_doc2llm_results(xlsx_path: Path, llm_work: Path,
                           output_map: Dict[str, Path],
                           llm_out: Optional[Path] = None) -> None:
    """把 doc2llm 结果写入问题行。

    ``output_map`` 来自 :func:`record_doc2pdf_results`，按输出后缀区分
    PDF 转 Word 与 Excel 清理两种处理方式。
    """
    workbook, ws = _open_issues_sheet(xlsx_path)
    if ws is None:
        return

    headers = _header_map(ws)
    widths = {"doc2llm状态": 14, "doc2llm输出": 46, "doc2llm错误": 46}
    if _ensure_columns(ws, headers, DOC2LLM_COLUMNS, widths):
        _default_status(ws, headers["doc2llm状态"])

    src_col = headers.get("源文件")
    dpdf_col = headers.get("doc2pdf状态")
    status_col = headers["doc2llm状态"]
    out_col = headers["doc2llm输出"]
    err_col = headers["doc2llm错误"]

    summary = _read_json(Path(llm_work) / "batch_summary.json")
    pdf_results: Dict[str, dict] = {}
    excel_results: Dict[str, dict] = {}
    if summary is not None:
        for item in summary.get("items") or []:
            for rel in _summary_member_rels(item):
                pdf_results[rel] = item
        for item in summary.get("excel_items") or []:
            rel = str(item.get("source") or "").replace("\\", "/")
            if rel:
                excel_results[rel] = item
    rel_by_key = {
        _norm_key(src): rel.replace("\\", "/")
        for rel, src in output_map.items()
    }

    if src_col is not None:
        for row in range(2, ws.max_row + 1):
            src_value = ws.cell(row, src_col).value
            key = _norm_key(src_value) if src_value else ""
            dpdf_status = ws.cell(row, dpdf_col).value if dpdf_col else "未处理"
            status = "跳过"
            output = ""
            error = ""
            if dpdf_status in ("成功", DOC2PDF_IMAGE_STATUS):
                rel = rel_by_key.get(key)
                if rel is None:
                    status = "跳过（非 PDF/Excel）"
                elif summary is None:
                    status = "跳过（doc2llm 未运行）"
                else:
                    suffix = Path(rel).suffix.lower()
                    if suffix == ".pdf" or suffix in DIRECT_IMAGE_SUFFIXES:
                        item = pdf_results.get(rel)
                        output_value = item.get("docx") if item else None
                    elif suffix in (".xlsx", ".xlsm"):
                        item = excel_results.get(rel)
                        output_value = item.get("output") if item else None
                    else:
                        item = None
                        output_value = None
                    if item is None:
                        status = "未处理"
                    elif item.get("status") == "ok":
                        status = "成功"
                        output = _display_output(output_value, llm_out)
                    else:
                        status = "失败"
                        error = str(item.get("error") or "")
            ws.cell(row, status_col, status)
            ws.cell(row, out_col, output)
            ws.cell(row, err_col, error)

    _save_workbook(workbook, xlsx_path)


# ---------------------------------------------------------------------------
# DOCX 版本链分支：问题 .docx 走 file_parser 版本链，不进入 doc2pdf
# ---------------------------------------------------------------------------
def _version_chain_targets(
    report: Dict[str, Any], suffix: str,
) -> List[Dict[str, Any]]:
    """按检测报告收集指定后缀的问题文件（含压缩包成员）。"""
    targets: List[Dict[str, Any]] = []

    def visit(node: Dict[str, Any], prefix: List[str]) -> None:
        parts = prefix + _rel_parts(str(node.get("relative") or ""))
        source_raw = node.get("source") or node.get("extracted") or ""
        members = node.get("members") or []
        is_archive = (
            node.get("kind") == "archive"
            or (bool(source_raw)
                and is_archive_name(Path(str(source_raw)).name))
            or bool(members)
        )
        if is_archive:
            if parts:
                for member in members:
                    visit(member, parts)
            return
        if node.get("status") != doc_check.STATUS_ISSUES:
            return
        if Path(str(source_raw)).suffix.lower() != suffix:
            detected = str(node.get("detected_format") or "")
            kind = str(node.get("kind") or "")
            real_match = (
                suffix == ".pdf" and (
                    detected == "pdf"
                    or (node.get("extension_mismatch") and kind == "pdf")
                )
            ) or (
                suffix == ".docx" and (
                    detected == "docx"
                    or (node.get("extension_mismatch") and kind == "word")
                )
            )
            if not real_match:
                return
        if not parts:
            return
        source = Path(str(source_raw)) if source_raw else Path()
        targets.append({
            "relative": "/".join(parts),
            "source": source,
            "source_raw": str(source_raw),
            "node": node,
            "key": _norm_key(source) if source_raw else "",
            "exists": bool(source_raw) and source.is_file(),
        })

    for top in report.get("files") or []:
        visit(top, [])
    return targets


def _docx_solver_targets(report: Dict[str, Any]) -> List[Dict[str, Any]]:
    """按检测报告收集需要走 DOCX 版本链的问题 .docx（含压缩包成员）。"""
    return _version_chain_targets(report, ".docx")


def _pdf_solver_targets(report: Dict[str, Any]) -> List[Dict[str, Any]]:
    """按检测报告收集需要走 PDF 版本链的问题 .pdf（含压缩包成员）。"""
    return _version_chain_targets(report, ".pdf")


def _node_problem_occurrences(node: Dict[str, Any]) -> Dict[str, int]:
    counts: Dict[str, int] = {}
    for issue in node.get("issues") or []:
        severity = issue.get("severity", doc_check.SEVERITY_PROBLEM)
        category = str(issue.get("category") or "")
        if severity == doc_check.SEVERITY_PROBLEM and category:
            counts[category] = counts.get(category, 0) + 1
    return counts


def _dedupe_reasons(reasons: Sequence[str]) -> List[str]:
    result: List[str] = []
    seen = set()
    for raw in reasons:
        reason = str(raw or "").strip()
        if not reason or reason == _ROUTINE_SKIP_REASON or reason in seen:
            continue
        seen.add(reason)
        result.append(reason)
    return result


def _version_summary_fields(
    *,
    stats: Optional[Dict[str, Any]],
    manifest: Optional[Dict[str, Any]],
    report_data: Optional[Dict[str, Any]],
    recheck_status: str,
    image_category: str = "word_images",
) -> Dict[str, Any]:
    before_occ_raw = (
        ((stats or {}).get("before") or {}).get("occurrences") or {}
    )
    after_occ_raw = (
        ((stats or {}).get("after") or {}).get("occurrences") or {}
    )
    before_occ = {str(key): int(value) for key, value in before_occ_raw.items()}
    after_occ = {str(key): int(value) for key, value in after_occ_raw.items()}
    remaining = sum(after_occ.values())

    accepted: List[str] = []
    recheck_failed = False
    for outcome in (manifest or {}).get("pass_outcomes") or []:
        status = outcome.get("status")
        if status == "accepted":
            version_id = str(outcome.get("version_id") or "")
            if version_id:
                accepted.append(version_id)
        elif (status == "failed"
              and str(outcome.get("reason") or "").startswith("复查失败")):
            recheck_failed = True
    if recheck_status == "" and recheck_failed:
        recheck_status = "failed"

    skip_reasons = _dedupe_reasons([
        str(item.get("reason") or "")
        for item in (manifest or {}).get("skipped_reasons") or []
        if isinstance(item, dict)
    ])

    processed: Dict[str, int] = {}
    image_disp = (report_data or {}).get("image_disposition") or {}
    image_count = (
        int(image_disp.get("processed") or 0)
        + int(image_disp.get("already_processed") or 0)
    )
    if image_count:
        processed[image_category] = image_count
    heading_disp = (report_data or {}).get("heading_disposition") or {}
    heading_count = int(heading_disp.get("processed") or 0)
    if heading_count:
        processed["heading_as_body"] = heading_count

    if recheck_status == "ok":
        recheck_label = "通过"
    elif recheck_status == "issues":
        recheck_label = "仍有问题（%d）" % remaining
    elif recheck_status == "failed":
        recheck_label = "复检失败"
    else:
        recheck_label = "未复查"

    return {
        "before_occurrences": before_occ,
        "after_occurrences": after_occ,
        "remaining": remaining,
        "executed": "→".join(accepted),
        "executed_passes": accepted,
        "recheck_status": recheck_status,
        "recheck_label": recheck_label,
        "skip_reason": "；".join(skip_reasons),
        "processed": processed,
    }


def _docx_summary_fields(
    *,
    stats: Optional[Dict[str, Any]],
    manifest: Optional[Dict[str, Any]],
    report_data: Optional[Dict[str, Any]],
    recheck_status: str,
) -> Dict[str, Any]:
    return _version_summary_fields(
        stats=stats,
        manifest=manifest,
        report_data=report_data,
        recheck_status=recheck_status,
        image_category="word_images",
    )


def _docx_solver_config(
    args: Optional[argparse.Namespace] = None,
) -> DocxSolverConfig:
    # workflow 侧只暴露总开关；各趟是否执行仍由检测报告中的能力位决定。
    base = DocxSolverConfig.from_dict(None)
    table_format_arg = (
        getattr(args, "docx_table_format", None)
        if args is not None else None
    )
    table_format = (
        str(table_format_arg) if table_format_arg else base.table_format
    )
    rule_inference_arg = (
        bool(getattr(args, "heading_rule_inference", False))
        if args is not None else False
    )
    return DocxSolverConfig(
        docx_solvers_enabled=True,
        enable_tables=True,
        enable_images=True,
        enable_headings=True,
        enable_toc_heading_levels=True,
        enable_heading_rule_inference=(
            base.enable_heading_rule_inference or rule_inference_arg
        ),
        table_format=table_format,
    )


def _docx_entry_failed(
    target: Dict[str, Any],
    *,
    fingerprint: str,
    error: str,
) -> Dict[str, Any]:
    before_occ = _node_problem_occurrences(target.get("node") or {})
    return {
        "relative": target.get("relative", ""),
        "source": target.get("source_raw", ""),
        "key": target.get("key", ""),
        "status": "failed",
        "final_docx": "",
        "final_version": "v0",
        "before_occurrences": before_occ,
        "after_occurrences": dict(before_occ),
        "remaining": sum(before_occ.values()),
        "executed": "",
        "executed_passes": [],
        "recheck_status": "",
        "recheck_label": "未复查",
        "skip_reason": "处理失败：%s" % error,
        "processed": {},
        "error": error,
        "fingerprint": fingerprint,
        "report": "",
        "manifest": "",
        "work_dir": "",
    }


def _run_docx_solvers_step(
    args: argparse.Namespace,
    outdir: Path,
    report_path: Path,
    state: Dict[str, Any],
    state_path: Path,
) -> List[Dict[str, Any]]:
    report = json.loads(Path(report_path).read_text(encoding="utf-8"))
    targets = _docx_solver_targets(report)
    docx_out = Path(outdir) / getattr(
        args, "docx_solver_name", DOCX_SOLVER_OUT_NAME)
    old_files = {}
    state_docx = state.get("docx_solvers")
    if isinstance(state_docx, dict) and isinstance(
            state_docx.get("files"), dict):
        old_files = state_docx["files"]

    config = _docx_solver_config(args)
    config_snapshot = config.to_dict()
    checks = _checks_from_args(args)
    recheck_word = None
    if bool(getattr(args, "no_word_com", False)) and hasattr(doc_check, "WordSession"):
        recheck_word = doc_check.WordSession()
        recheck_word.disabled = True
    model_client = None
    if targets:
        try:
            workdir = docx_out / "llm"
            model_client = create_doc2llm_model_client(
                source_path=targets[0]["source"]
                if targets[0].get("exists") else None,
                workdir=workdir,
            )
        except Exception as exc:  # noqa: BLE001
            LOG.warning("创建 docx 版本链模型客户端失败，将记录未处理原因: %s",
                        exc)
            model_client = None

    results: List[Dict[str, Any]] = []
    new_files: Dict[str, Any] = {}
    for target in targets:
        rel = str(target.get("relative") or "")
        source = Path(target.get("source") or "")
        fingerprint = _hash_payload({
            "file": _file_signature(source) if target.get("exists") else None,
            "config": config_snapshot,
            "checks": _check_settings(args),
        })
        if not target.get("exists"):
            entry = _docx_entry_failed(
                target, fingerprint=fingerprint,
                error="源文件不存在: %s" % target.get("source_raw", ""))
            results.append(entry)
            new_files[rel] = entry
            continue

        existing = old_files.get(rel) if args.resume else None
        if (isinstance(existing, dict)
                and existing.get("status") == "done"
                and existing.get("fingerprint") == fingerprint
                and existing.get("final_docx")
                and Path(str(existing.get("final_docx"))).is_file()):
            LOG.info("断点续跑：DOCX 版本链已完成，跳过: %s", rel)
            results.append(dict(existing))
            new_files[rel] = existing
            continue

        leaf = docx_out / Path(rel).with_suffix("")
        if leaf.exists():
            LOG.info("清理旧的 DOCX 版本链输出目录: %s", leaf)
            shutil.rmtree(leaf, ignore_errors=True)
        try:
            result = process_docx(
                source,
                target.get("node") or {},
                config,
                out_dir=leaf,
                model_client=model_client,
                per_source_subdir=False,
                checks=checks,
                word=recheck_word,
            )
        except Exception as exc:  # noqa: BLE001
            LOG.warning("DOCX 版本链处理失败，回退原件: %s（%s: %s）",
                        rel, type(exc).__name__, exc)
            entry = _docx_entry_failed(
                target, fingerprint=fingerprint,
                error="%s: %s" % (type(exc).__name__, exc))
            results.append(entry)
            new_files[rel] = entry
            continue

        final_report = None
        try:
            final_report = (result.recheck_reports or {}).get(
                result.final_version)
        except Exception:  # noqa: BLE001
            final_report = None
        recheck_status = final_report.status if final_report is not None else ""
        fields = _docx_summary_fields(
            stats=result.stats,
            manifest=result.manifest,
            report_data=result.report,
            recheck_status=recheck_status,
        )
        entry = {
            "relative": rel,
            "source": str(source),
            "key": target.get("key") or _norm_key(source),
            "status": "done",
            "final_docx": str(result.final_docx),
            "final_version": str(result.final_version or "v0"),
            "error": "",
            "fingerprint": fingerprint,
            "report": str(Path(result.work_dir) / "report.json"),
            "manifest": str(result.manifest_path),
            "work_dir": str(result.work_dir),
        }
        entry.update(fields)
        results.append(entry)
        new_files[rel] = entry
        LOG.info("DOCX 版本链完成: %s → %s（%s）", rel,
                 entry["final_version"], entry["executed"] or "无变更")

    state["docx_solvers"] = {"files": new_files}
    _save_state(state_path, state)
    return results


def _checks_from_args(args: argparse.Namespace) -> doc_check.Checks:
    settings = _check_settings(args)
    return doc_check.Checks(
        headings=settings["heading"],
        images=settings["image"],
        tables=settings["table"],
        table_nested=settings["table_nested"],
        table_cross_page=settings["table_cross_page"],
        table_unruled=settings["table_unruled"],
        table_exists=settings["table_exists"],
        heading_rule_inference=settings["heading_rule_inference"],
        scanned=settings["scanned"],
        landscape=settings["landscape"],
        excel_header=settings["excel_header"],
        excel_merged=settings["excel_merged"],
        ppt=settings["ppt"],
        real_format_detection=settings["real_format_detection"],
    )


def _pdf_solver_config(
    args: Optional[argparse.Namespace] = None,
) -> PdfSolverConfig:
    config = PdfSolverConfig.from_dict(None)
    baseline = getattr(args, "pdf_baseline", None) if args is not None else None
    if baseline:
        config.pdf_baseline = str(baseline)
    config.enable_tables = True
    config.enable_images = True
    config.enable_headings = True
    config.enable_toc_heading_levels = True
    for field_name, attr in (
        ("relevel_b_pages", "pdf_relevel_b_pages"),
        ("pdf_baseline_mineru", "pdf_baseline_mineru"),
        ("pdf_baseline_merge_paragraphs", "pdf_baseline_merge_paragraphs"),
    ):
        value = getattr(args, attr, None) if args is not None else None
        if value is not None:
            setattr(config, field_name, bool(value))
    mineru_url = (
        getattr(args, "pdf_baseline_mineru_url", None)
        if args is not None else None
    )
    if mineru_url:
        config.pdf_baseline_mineru_url = str(mineru_url)
    return config


def _pdf_route_label(
    doc_route: str,
    b_route_counts: Optional[Dict[str, Any]] = None,
) -> str:
    route = str(doc_route or "").strip().lower()
    if route == "all_code":
        return "A"
    if route == "mixed":
        return "Mixed"
    if route == "all_model":
        counts = {
            str(key).strip().lower(): int(value or 0)
            for key, value in (b_route_counts or {}).items()
        }
        mineru = int(counts.get("mineru", 0))
        vlm = int(counts.get("vlm", 0) or counts.get("vision", 0))
        if mineru and vlm:
            return "M+VLM"
        if mineru:
            return "M"
        if vlm:
            return "VLM"
        return "B"
    return doc_route or ""


def _pdf_route_info(
    manifest: Optional[Dict[str, Any]],
    report_data: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    baseline: Dict[str, Any] = {}
    if isinstance(report_data, dict):
        baseline = dict(report_data.get("baseline") or {})
    if not baseline and isinstance(manifest, dict):
        baseline = dict(manifest.get("baseline") or {})
    doc_route = str(baseline.get("doc_route") or "")
    b_counts = {
        str(key): int(value or 0)
        for key, value in (baseline.get("b_route_counts") or {}).items()
    }
    return {
        "route": _pdf_route_label(doc_route, b_counts),
        "doc_route": doc_route,
        "baseline_version": str(baseline.get("baseline_version") or ""),
        "pdf_baseline": str(baseline.get("pdf_baseline") or ""),
        "code_pages": list(baseline.get("code_pages") or []),
        "model_pages": list(baseline.get("model_pages") or []),
        "b_route_counts": b_counts,
        "mineru": dict(baseline.get("mineru") or {}),
    }


def _pdf_summary_fields(
    *,
    stats: Optional[Dict[str, Any]],
    manifest: Optional[Dict[str, Any]],
    report_data: Optional[Dict[str, Any]],
    recheck_status: str,
) -> Dict[str, Any]:
    fields = _version_summary_fields(
        stats=stats,
        manifest=manifest,
        report_data=report_data,
        recheck_status=recheck_status,
        image_category="pdf_images",
    )
    fields.update(_pdf_route_info(manifest, report_data))
    return fields


def _pdf_entry_failed(
    target: Dict[str, Any],
    *,
    fingerprint: str,
    error: str,
) -> Dict[str, Any]:
    before_occ = _node_problem_occurrences(target.get("node") or {})
    return {
        "relative": target.get("relative", ""),
        "source": target.get("source_raw", ""),
        "key": target.get("key", ""),
        "status": "failed",
        "final_docx": "",
        "final_version": "v0",
        "before_occurrences": before_occ,
        "after_occurrences": dict(before_occ),
        "remaining": sum(before_occ.values()),
        "executed": "",
        "executed_passes": [],
        "recheck_status": "",
        "recheck_label": "未复查",
        "skip_reason": "处理失败：%s" % error,
        "processed": {},
        "route": "",
        "doc_route": "",
        "baseline_version": "",
        "pdf_baseline": "",
        "code_pages": [],
        "model_pages": [],
        "b_route_counts": {},
        "mineru": {},
        "error": error,
        "fingerprint": fingerprint,
        "report": "",
        "manifest": "",
        "work_dir": "",
    }


def _run_pdf_solvers_step(
    args: argparse.Namespace,
    outdir: Path,
    report_path: Path,
    state: Dict[str, Any],
    state_path: Path,
) -> List[Dict[str, Any]]:
    report = json.loads(Path(report_path).read_text(encoding="utf-8"))
    targets = _pdf_solver_targets(report)
    pdf_out = Path(outdir) / (
        getattr(args, "pdf_version_chain_name", None)
        or getattr(args, "pdf_solver_name", None)
        or PDF_VERSION_OUT_NAME
    )
    old_files = {}
    state_pdf = state.get("pdf_version_chain") or state.get("pdf_solvers")
    if isinstance(state_pdf, dict) and isinstance(
            state_pdf.get("files"), dict):
        old_files = state_pdf["files"]

    config = _pdf_solver_config(args)
    config_snapshot = config.to_dict()
    checks = _checks_from_args(args)
    model_client = None
    if targets:
        try:
            workdir = pdf_out / "llm"
            model_client = create_doc2llm_model_client(
                source_path=targets[0]["source"]
                if targets[0].get("exists") else None,
                workdir=workdir,
            )
        except Exception as exc:  # noqa: BLE001
            LOG.warning("创建 PDF 版本链模型客户端失败，将记录未处理原因: %s",
                        exc)
            model_client = None

    results: List[Dict[str, Any]] = []
    new_files: Dict[str, Any] = {}
    for target in targets:
        rel = str(target.get("relative") or "")
        source = Path(target.get("source") or "")
        fingerprint = _hash_payload({
            "file": _file_signature(source) if target.get("exists") else None,
            "config": config_snapshot,
            "checks": _check_settings(args),
        })
        if not target.get("exists"):
            entry = _pdf_entry_failed(
                target, fingerprint=fingerprint,
                error="源文件不存在: %s" % target.get("source_raw", ""))
            results.append(entry)
            new_files[rel] = entry
            continue

        existing = old_files.get(rel) if args.resume else None
        if (isinstance(existing, dict)
                and existing.get("status") == "done"
                and existing.get("fingerprint") == fingerprint
                and existing.get("final_docx")
                and Path(str(existing.get("final_docx"))).is_file()):
            LOG.info("断点续跑：PDF 版本链已完成，跳过: %s", rel)
            results.append(dict(existing))
            new_files[rel] = existing
            continue

        leaf = pdf_out / Path(rel).with_suffix("")
        if leaf.exists():
            LOG.info("清理旧的 PDF 版本链输出目录: %s", leaf)
            shutil.rmtree(leaf, ignore_errors=True)
        try:
            result = process_pdf(
                source,
                target.get("node") or {},
                config,
                out_dir=leaf,
                model_client=model_client,
                checks=checks,
                per_source_subdir=False,
            )
        except Exception as exc:  # noqa: BLE001
            LOG.warning("PDF 版本链处理失败，回退原件: %s（%s: %s）",
                        rel, type(exc).__name__, exc)
            entry = _pdf_entry_failed(
                target, fingerprint=fingerprint,
                error="%s: %s" % (type(exc).__name__, exc))
            results.append(entry)
            new_files[rel] = entry
            continue

        final_report = None
        try:
            final_report = (getattr(result, "recheck_reports", None) or {}).get(
                result.final_version)
        except Exception:  # noqa: BLE001
            final_report = None
        recheck_status = getattr(final_report, "status", "")
        fields = _pdf_summary_fields(
            stats=getattr(result, "stats", None),
            manifest=getattr(result, "manifest", None),
            report_data=getattr(result, "report", None),
            recheck_status=recheck_status,
        )
        work_dir = Path(str(getattr(result, "work_dir", "") or leaf))
        entry = {
            "relative": rel,
            "source": str(source),
            "key": target.get("key") or _norm_key(source),
            "status": "done",
            "final_docx": str(result.final_docx),
            "final_version": str(result.final_version or "v0"),
            "error": "",
            "fingerprint": fingerprint,
            "report": str(work_dir / "report.json"),
            "manifest": str(getattr(result, "manifest_path", "")),
            "work_dir": str(work_dir),
        }
        entry.update(fields)
        results.append(entry)
        new_files[rel] = entry
        LOG.info("PDF 版本链完成: %s → %s（路线 %s，%s）", rel,
                 entry["final_version"], entry["route"] or "未判定",
                 entry["executed"] or "无变更")

    state["pdf_version_chain"] = {"files": new_files}
    state["pdf_solvers"] = {"files": new_files}
    _save_state(state_path, state)
    return results


def record_pdf_solver_results(
    xlsx_path: Path,
    pdf_results: Sequence[Dict[str, Any]],
) -> None:
    """把 PDF 版本链结果写入“有问题的”工作表新增列。"""
    workbook, ws = _open_issues_sheet(xlsx_path)
    if ws is None:
        return
    headers = _header_map(ws)
    widths = {
        "处理路线": 18, "执行趟": 14, "最终版本": 12,
        "剩余问题数": 12, "复检结果": 18, "跳过/不处理原因": 48,
        "路线": 12,
    }
    _ensure_columns(ws, headers, PDF_SOLVER_COLUMNS, widths)
    route_col = headers["处理路线"]
    for row in range(2, ws.max_row + 1):
        if not ws.cell(row, route_col).value:
            ws.cell(row, route_col, "原有链路")

    row_map = _rows_by_source(ws, headers)
    for entry in pdf_results or []:
        key = str(entry.get("key") or "")
        if not key and entry.get("source"):
            key = _norm_key(entry["source"])
        rows = row_map.get(key, [])
        if not rows:
            continue
        for row in rows:
            ws.cell(row, headers["处理路线"], PDF_ROUTE_LABEL)
            ws.cell(row, headers["路线"], entry.get("route", ""))
            ws.cell(row, headers["执行趟"], entry.get("executed", ""))
            ws.cell(row, headers["最终版本"], entry.get("final_version", ""))
            ws.cell(row, headers["剩余问题数"],
                    int(entry.get("remaining", 0) or 0))
            ws.cell(row, headers["复检结果"],
                    entry.get("recheck_label", "未复查"))
            ws.cell(row, headers["跳过/不处理原因"],
                    entry.get("skip_reason", ""))
    _save_workbook(workbook, xlsx_path)


def record_docx_solver_results(
    xlsx_path: Path,
    docx_results: Sequence[Dict[str, Any]],
) -> None:
    """把 DOCX 版本链结果写入“有问题的”工作表新增列。"""
    workbook, ws = _open_issues_sheet(xlsx_path)
    if ws is None:
        return
    headers = _header_map(ws)
    widths = {
        "处理路线": 18, "执行趟": 14, "最终版本": 12,
        "剩余问题数": 12, "复检结果": 18, "跳过/不处理原因": 48,
    }
    _ensure_columns(ws, headers, DOCX_SOLVER_COLUMNS, widths)
    route_col = headers["处理路线"]
    for row in range(2, ws.max_row + 1):
        if not ws.cell(row, route_col).value:
            ws.cell(row, route_col, "原有链路")

    row_map = _rows_by_source(ws, headers)
    for entry in docx_results or []:
        key = str(entry.get("key") or "")
        if not key and entry.get("source"):
            key = _norm_key(entry["source"])
        rows = row_map.get(key, [])
        if not rows:
            continue
        for row in rows:
            ws.cell(row, headers["处理路线"], DOCX_ROUTE_LABEL)
            ws.cell(row, headers["执行趟"], entry.get("executed", ""))
            ws.cell(row, headers["最终版本"], entry.get("final_version", ""))
            ws.cell(row, headers["剩余问题数"],
                    int(entry.get("remaining", 0) or 0))
            ws.cell(row, headers["复检结果"],
                    entry.get("recheck_label", "未复查"))
            ws.cell(row, headers["跳过/不处理原因"],
                    entry.get("skip_reason", ""))
    _save_workbook(workbook, xlsx_path)


def _docx_state_results(
    state: Dict[str, Any],
) -> Optional[List[Dict[str, Any]]]:
    data = state.get("docx_solvers")
    if not isinstance(data, dict):
        return None
    files = data.get("files")
    if not isinstance(files, dict) or not files:
        return None
    return [dict(item) for item in files.values() if isinstance(item, dict)]


def _discover_docx_results(docx_out: Path) -> List[Dict[str, Any]]:
    """在 final 单步骤/状态缺失时，从 DOCX 版本链 manifest 重建摘要。"""
    root = Path(docx_out)
    results: List[Dict[str, Any]] = []
    if not root.is_dir():
        return results
    for manifest_path in sorted(root.rglob("manifest.json")):
        data = _read_json(manifest_path)
        if not isinstance(data, dict) or data.get("tool") != "file_parser":
            continue
        source_info = data.get("source") or {}
        source_raw = str(source_info.get("path") or "")
        final_rel = str(data.get("final_docx") or "")
        if not source_raw or not final_rel:
            continue
        work_dir = manifest_path.parent
        final_docx = (work_dir / final_rel).resolve()
        if not final_docx.is_file():
            continue
        relative = work_dir.relative_to(root).as_posix()
        suffix = Path(source_raw).suffix or ".docx"
        if not relative.lower().endswith(suffix.lower()):
            relative += suffix
        report_data = _read_json(work_dir / "report.json") or {}
        final_version = str(data.get("final_version") or "v0")
        recheck_status = ""
        for outcome in data.get("pass_outcomes") or []:
            if (outcome.get("status") == "accepted"
                    and outcome.get("version_id") == final_version):
                recheck_status = str(
                    (outcome.get("recheck") or {}).get("status") or "")
        fields = _docx_summary_fields(
            stats=data.get("stats"),
            manifest=data,
            report_data=report_data if isinstance(report_data, dict) else {},
            recheck_status=recheck_status,
        )
        entry = {
            "relative": relative,
            "source": source_raw,
            "key": _norm_key(source_raw),
            "status": "done",
            "final_docx": str(final_docx),
            "final_version": final_version,
            "error": "",
            "fingerprint": "",
            "report": str(work_dir / "report.json"),
            "manifest": str(manifest_path),
            "work_dir": str(work_dir),
        }
        entry.update(fields)
        results.append(entry)
    return results


def _docx_outputs_map(
    docx_results: Optional[Sequence[Dict[str, Any]]],
) -> Dict[str, Dict[str, str]]:
    mapping: Dict[str, Dict[str, str]] = {}
    for entry in docx_results or []:
        if entry.get("status") != "done":
            continue
        key = str(entry.get("key") or "")
        relative_parts = _rel_parts(str(entry.get("relative") or ""))
        final_docx = Path(str(entry.get("final_docx") or ""))
        if not key or not relative_parts or not final_docx.is_file():
            continue
        mapping[key] = {
            "path": str(final_docx),
            "relative": "/".join(relative_parts),
        }
    return mapping


def _pdf_outputs_map(
    pdf_results: Optional[Sequence[Dict[str, Any]]],
) -> Dict[str, Dict[str, str]]:
    mapping: Dict[str, Dict[str, str]] = {}
    for entry in pdf_results or []:
        if entry.get("status") != "done":
            continue
        key = str(entry.get("key") or "")
        relative_parts = _rel_parts(str(entry.get("relative") or ""))
        final_docx = Path(str(entry.get("final_docx") or ""))
        if not key or not relative_parts or not final_docx.is_file():
            continue
        mapping[key] = {
            "path": str(final_docx),
            "relative": "/".join(relative_parts[:-1] + [
                Path(relative_parts[-1]).with_suffix(".docx").name,
            ]),
        }
    return mapping


def _pdf_state_results(
    state: Dict[str, Any],
) -> Optional[List[Dict[str, Any]]]:
    data = state.get("pdf_version_chain") or state.get("pdf_solvers")
    if not isinstance(data, dict):
        return None
    files = data.get("files")
    if not isinstance(files, dict) or not files:
        return None
    return [dict(item) for item in files.values() if isinstance(item, dict)]


def _discover_pdf_results(pdf_out: Path) -> List[Dict[str, Any]]:
    """在 final 单步骤/状态缺失时，从 PDF 版本链 manifest 重建摘要。"""
    root = Path(pdf_out)
    results: List[Dict[str, Any]] = []
    if not root.is_dir():
        return results
    for manifest_path in sorted(root.rglob("manifest.json")):
        data = _read_json(manifest_path)
        if not isinstance(data, dict) or data.get("tool") != "file_parser":
            continue
        source_info = data.get("source") or {}
        source_raw = str(source_info.get("path") or "")
        final_rel = str(data.get("final_docx") or "")
        if not source_raw or not final_rel:
            continue
        if Path(source_raw).suffix.lower() != ".pdf":
            continue
        work_dir = manifest_path.parent
        final_docx = (work_dir / final_rel).resolve()
        if not final_docx.is_file():
            continue
        relative = work_dir.relative_to(root).as_posix()
        suffix = Path(source_raw).suffix or ".pdf"
        if not relative.lower().endswith(suffix.lower()):
            relative += suffix
        report_data = _read_json(work_dir / "report.json") or {}
        final_version = str(data.get("final_version") or "v0")
        recheck_status = ""
        for outcome in data.get("pass_outcomes") or []:
            if (outcome.get("status") == "accepted"
                    and outcome.get("version_id") == final_version):
                recheck_status = str(
                    (outcome.get("recheck") or {}).get("status") or "")
        fields = _pdf_summary_fields(
            stats=data.get("stats"),
            manifest=data,
            report_data=report_data if isinstance(report_data, dict) else {},
            recheck_status=recheck_status,
        )
        entry = {
            "relative": relative,
            "source": source_raw,
            "key": _norm_key(source_raw),
            "status": "done",
            "final_docx": str(final_docx),
            "final_version": final_version,
            "error": "",
            "fingerprint": "",
            "report": str(work_dir / "report.json"),
            "manifest": str(manifest_path),
            "work_dir": str(work_dir),
        }
        entry.update(fields)
        results.append(entry)
    return results


# ---------------------------------------------------------------------------
# 处理后目录：按 doc_check 报告结构镜像整理
# ---------------------------------------------------------------------------
def _posix(value) -> str:
    return str(value or "").replace("\\", "/")


def _free_target(target: Path, used: set) -> Path:
    candidate = target
    index = 1
    while candidate.exists() or _norm_key(candidate) in used:
        candidate = target.with_name(
            "%s_%d%s" % (target.stem, index, target.suffix))
        index += 1
    return candidate


def _copy_into(src: Path, target: Path, used: set) -> Optional[Path]:
    if not src.is_file():
        return None
    target = _free_target(target, used)
    target.parent.mkdir(parents=True, exist_ok=True)
    try:
        shutil.copy2(str(src), str(target))
    except OSError as exc:
        LOG.warning("复制到处理后目录失败 %s -> %s: %s", src, target, exc)
        return None
    used.add(_norm_key(target))
    return target


def _manifest_outputs(pdf_out: Path, input_dir: Path,
                      input_index: Dict[str, Path]) -> Dict[str, List[str]]:
    """doc2pdf 输出相对路径按原始源文件分组。"""
    grouped: Dict[str, List[str]] = {}
    manifest = _read_json(Path(pdf_out) / "manifest.json") or {}
    input_root = Path(input_dir).resolve()
    for artifact in manifest.get("artifacts") or []:
        source = artifact.get("source")
        rel_parts = _rel_parts(_posix(artifact.get("relative_output")))
        if not source or not rel_parts:
            continue
        # 清单来自外部文件，重新用安全片段拼回相对路径，防止 ../ 或 ADS。
        rel = "/".join(rel_parts)
        try:
            rel_input = Path(str(source)).resolve().relative_to(
                input_root).as_posix()
        except (OSError, ValueError):
            continue
        original = input_index.get(rel_input)
        if original is None:
            continue
        grouped.setdefault(_norm_key(original), []).append(rel)
    return grouped


def _llm_output_index(
    summary: Optional[dict],
) -> Tuple[Dict[str, Path], Dict[str, Path]]:
    """按 doc2llm 汇总建立 PDF->Word、Excel 相对路径->清理结果索引。"""
    docx_by_pdf: Dict[str, Path] = {}
    excel_by_rel: Dict[str, Path] = {}
    if summary is None:
        return docx_by_pdf, excel_by_rel
    for item in summary.get("items") or []:
        if item.get("status") != "ok" or not item.get("docx"):
            continue
        for rel in _summary_member_rels(item):
            docx_by_pdf[rel] = Path(str(item["docx"]))
    for item in summary.get("excel_items") or []:
        rel = _posix(item.get("source"))
        if rel and item.get("status") == "ok" and item.get("output"):
            excel_by_rel[rel] = Path(str(item["output"]))
    return docx_by_pdf, excel_by_rel


def _report_descendants(item: dict):
    for member in item.get("members") or []:
        yield member
        yield from _report_descendants(member)


def _handle_report_item(item: dict, prefix: List[str], final_root: Path,
                        used: set, final_map: Dict[str, List[Path]]) -> None:
    """把一个报告节点（文件/压缩包/成员）复制到处理后目录。"""
    parts = prefix + _rel_parts(item.get("relative", ""))
    source_raw = item.get("source") or ""
    key = _norm_key(source_raw) if source_raw else ""
    status = item.get("status")
    members = item.get("members") or []
    is_archive = (item.get("kind") == "archive"
                  or (bool(source_raw)
                      and is_archive_name(Path(source_raw).name)))
    if is_archive and members and status == doc_check.STATUS_ISSUES:
        # 有问题的压缩包：不复制压缩包本身，展开为处理后目录
        for member in members:
            _handle_report_item(member, parts, final_root, used, final_map)
        directory = final_root.joinpath(*parts) if parts else final_root
        directory.mkdir(parents=True, exist_ok=True)
        final_map[key] = [directory]
        return
    src = Path(source_raw)
    if not src.is_file():
        LOG.warning("处理后目录缺少源文件，已跳过: %s", source_raw)
        return
    if not parts:
        LOG.warning("检测报告缺少相对路径，已跳过: %s", source_raw)
        return
    if status == doc_check.STATUS_ISSUES and key in final_map:
        return
    copied = _copy_into(src, final_root.joinpath(*parts), used)
    if copied is None:
        return
    final_map[key] = [copied]
    if is_archive and members:
        # 正常压缩包整体复制，成员的最终位置即压缩包本身
        for member in _report_descendants(item):
            member_source = member.get("source") or ""
            if member_source:
                final_map.setdefault(_norm_key(member_source), [copied])


def build_final_output(report_path: Path, final_root: Path, pdf_out: Path,
                       llm_work: Path, input_dir: Path,
                       input_index: Dict[str, Path],
                       docx_outputs: Optional[Dict[str, Dict[str, str]]] = None,
                       pdf_outputs: Optional[Dict[str, Dict[str, str]]] = None
                       ) -> Dict[str, List[Path]]:
    """按检测报告的原始目录结构组装处理后目录。

    - 有问题文件的处理结果（Word/PDF/清理后的 Excel/图片等）按原相对路径落盘；
    - DOCX/PDF 版本链的最终版本按原相对路径落盘并覆盖原件位置；
    - 正常与不支持的文件原样复制；
    - 有问题的压缩包展开后按“压缩包名/成员路径”落盘，正常的压缩包整体复制；
    - 处理失败的问题文件回退为原件，保证文档不丢失。
    返回 ``源文件键 -> 最终路径列表``。
    """
    final_root = Path(final_root)
    if final_root.exists():
        LOG.info("清理旧的处理后目录: %s", final_root)
        shutil.rmtree(final_root, ignore_errors=True)
    final_root.mkdir(parents=True, exist_ok=True)

    summary = _read_json(Path(llm_work) / "batch_summary.json")
    docx_by_pdf, excel_by_rel = _llm_output_index(summary)
    report = json.loads(Path(report_path).read_text(encoding="utf-8"))

    grouped = _manifest_outputs(pdf_out, input_dir, input_index)
    used: set = set()
    final_map: Dict[str, List[Path]] = {}
    for key, rels in grouped.items():
        paths: List[Path] = []
        for rel in rels:
            produced = Path(pdf_out) / rel
            target = final_root / rel
            source_file: Optional[Path] = None
            suffix = Path(rel).suffix.lower()
            if suffix == ".pdf":
                word = docx_by_pdf.get(rel)
                if word is not None and word.is_file():
                    source_file = word
                    target = target.with_suffix(".docx")
                elif produced.is_file():
                    source_file = produced
            elif suffix in (".xlsx", ".xlsm"):
                cleaned = excel_by_rel.get(rel)
                if cleaned is not None and cleaned.is_file():
                    source_file = cleaned
                    target = final_root / Path(rel).parent / cleaned.name
                elif produced.is_file():
                    source_file = produced
            elif produced.is_file():
                source_file = produced
            if source_file is None:
                continue
            copied = _copy_into(source_file, target, used)
            if copied is not None:
                paths.append(copied)
        if paths:
            final_map[key] = paths

    # 直通图片没有 doc2pdf 清单条目：按 doc2llm 汇总里的 docx 输出落盘。
    # 开启同目录图片合并时，一个汇总项对应多个图片成员，只落一个 docx，
    # 但每个源图片都映射到同一个最终路径。
    direct_images = _load_direct_images(pdf_out, input_index, input_dir)
    report_source_keys = {
        _norm_key(path) for path in input_index.values()
    }
    for item in (summary or {}).get("items") or []:
        if item.get("status") != "ok" or not item.get("docx"):
            continue
        rels = _summary_member_rels(item)
        if not rels or not all(_is_direct_image(rel) for rel in rels):
            continue
        originals: List[Tuple[str, Path]] = []
        for rel in rels:
            original = direct_images.get(rel)
            if original is None:
                original = input_index.get(rel)
            if (original is None
                    or _norm_key(original) not in report_source_keys):
                originals = []
                break
            originals.append((rel, original))
        word = Path(str(item["docx"]))
        if not originals or not word.is_file():
            continue
        relative_output = _posix(
            item.get("relative_output")
        ).strip("/")
        parts = _rel_parts(relative_output)
        if not parts:
            parts = _rel_parts(rels[0])
            if parts:
                parts[-1] = str(Path(parts[-1]).with_suffix(".docx"))
        if not parts:
            continue
        target = final_root.joinpath(*parts)
        copied = _copy_into(word, target, used)
        if copied is None:
            continue
        for _rel, original in originals:
            key = _norm_key(original)
            final_map.setdefault(key, [])
            if copied not in final_map[key]:
                final_map[key].append(copied)

    for key, info in (docx_outputs or {}).items():
        parts = _rel_parts(str((info or {}).get("relative") or ""))
        final_docx = Path(str((info or {}).get("path") or ""))
        if not key or not parts or not final_docx.is_file():
            continue
        copied = _copy_into(final_docx, final_root.joinpath(*parts), used)
        if copied is not None:
            final_map.setdefault(key, [])
            final_map[key].append(copied)

    for key, info in (pdf_outputs or {}).items():
        parts = _rel_parts(str((info or {}).get("relative") or ""))
        final_docx = Path(str((info or {}).get("path") or ""))
        if not key or not parts or not final_docx.is_file():
            continue
        copied = _copy_into(final_docx, final_root.joinpath(*parts), used)
        if copied is not None:
            final_map.setdefault(key, [])
            final_map[key].append(copied)

    for item in report.get("files") or []:
        _handle_report_item(item, [], final_root, used, final_map)
    LOG.info("处理后目录: %s（%d 个源文件）", final_root, len(final_map))
    return final_map


def record_final_paths(xlsx_path: Path,
                       final_map: Dict[str, List[Path]]) -> None:
    """把最终路径写入检测报告三个工作表的同名新列。"""
    workbook = _open_report_workbook(xlsx_path)
    if workbook is None:
        return
    try:
        from openpyxl.styles import Font
        from openpyxl.utils import get_column_letter

        for title, _status in doc_check.REPORT_SHEETS:
            if title not in workbook.sheetnames:
                continue
            ws = workbook[title]
            headers = _header_map(ws)
            if FINAL_COLUMN not in headers:
                col = ws.max_column + 1
                ws.cell(1, col, FINAL_COLUMN).font = Font(bold=True)
                ws.column_dimensions[get_column_letter(col)].width = 64
                headers[FINAL_COLUMN] = col
            src_col = headers.get("源文件")
            if src_col is None:
                continue
            col = headers[FINAL_COLUMN]
            for row in range(2, ws.max_row + 1):
                value = ws.cell(row, src_col).value
                paths = final_map.get(_norm_key(value)) if value else None
                if paths:
                    ws.cell(row, col, "；".join(str(path) for path in paths))
    finally:
        _save_workbook(workbook, xlsx_path)


# ---------------------------------------------------------------------------
# 问题指标：每类问题的文档数与问题数
# ---------------------------------------------------------------------------
def issue_metrics(
    report: Dict[str, Any],
    docx_results: Optional[Sequence[Dict[str, Any]]] = None,
    pdf_results: Optional[Sequence[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """按问题类别统计“涉及文档数”和“问题数量”及处理前后对比。

    文档数按源文件去重（同一文档的同类问题只算 1 个文档），压缩包
    成员单独作为文档统计。``docx_results`` / ``pdf_results`` 提供版本链
    的复查后统计，用于计算处理后的文档数/问题数、已修复、已处置与剩余问题。
    """
    docx_by_key: Dict[str, Dict[str, Any]] = {}
    for entry in list(docx_results or []) + list(pdf_results or []):
        if not isinstance(entry, dict):
            continue
        key = str(entry.get("key") or "")
        if not key and entry.get("source"):
            key = _norm_key(entry["source"])
        if key:
            docx_by_key[key] = entry

    before_docs: Dict[str, set] = {}
    after_docs: Dict[str, set] = {}
    before_counts: Dict[str, int] = {}
    after_counts: Dict[str, int] = {}
    fixed_docs: Dict[str, set] = {}
    fixed_counts: Dict[str, int] = {}
    processed_counts: Dict[str, int] = {}
    total_docs = 0
    problem_docs = 0
    total_issues = 0
    after_problem_docs = 0
    after_total_issues = 0

    def visit(node: Dict[str, Any], prefix: List[str]) -> None:
        nonlocal total_docs, problem_docs, total_issues
        nonlocal after_problem_docs, after_total_issues
        total_docs += 1
        parts = prefix + _rel_parts(str(node.get("relative") or ""))
        source_raw = str(node.get("source") or "")
        key = source_raw or "/".join(parts)
        before: Dict[str, int] = {}
        for issue in node.get("issues") or []:
            severity = issue.get("severity", doc_check.SEVERITY_PROBLEM)
            category = str(issue.get("category") or "")
            if severity == doc_check.SEVERITY_PROBLEM and category:
                before[category] = before.get(category, 0) + 1

        matched = docx_by_key.get(_norm_key(source_raw)) if source_raw else None
        if matched is not None:
            raw_after = matched.get("after_occurrences") or {}
            after = {
                str(cat): int(value)
                for cat, value in raw_after.items()
                if int(value or 0) > 0
            }
            processed_map = matched.get("processed") or {}
        else:
            after = dict(before)
            processed_map = {}

        if before:
            problem_docs += 1
        if after:
            after_problem_docs += 1
        for category, value in before.items():
            before_docs.setdefault(category, set()).add(key)
            before_counts[category] = before_counts.get(category, 0) + value
            total_issues += value
        for category, value in after.items():
            after_docs.setdefault(category, set()).add(key)
            after_counts[category] = after_counts.get(category, 0) + value
            after_total_issues += value

        categories = set(before) | set(after) | set(processed_map)
        for category in categories:
            b_val = int(before.get(category, 0))
            a_val = int(after.get(category, 0))
            fixed = max(0, b_val - a_val)
            if fixed > 0:
                fixed_docs.setdefault(category, set()).add(key)
                fixed_counts[category] = (
                    fixed_counts.get(category, 0) + fixed)
            proc = int(processed_map.get(category, 0) or 0)
            if b_val > 0:
                proc = min(proc, b_val)
            if b_val > 0 or proc > 0:
                processed_counts[category] = (
                    processed_counts.get(category, 0) + max(fixed, proc))

        for member in node.get("members") or []:
            visit(member, parts)

    for top in report.get("files") or []:
        visit(top, [])

    all_categories = (
        set(before_docs) | set(after_docs) | set(fixed_counts)
        | set(processed_counts)
    )
    rows = []
    for category in all_categories:
        rows.append({
            "category": category,
            "label": CATEGORY_LABELS.get(category, category),
            "documents": len(before_docs.get(category, set())),
            "count": int(before_counts.get(category, 0)),
            "after_documents": len(after_docs.get(category, set())),
            "after_count": int(after_counts.get(category, 0)),
            "fixed_documents": len(fixed_docs.get(category, set())),
            "fixed_count": int(fixed_counts.get(category, 0)),
            "processed_count": int(processed_counts.get(category, 0)),
            "remaining_count": int(after_counts.get(category, 0)),
        })
    rows.sort(key=lambda row: (-row["documents"], -row["count"],
                               row["category"]))
    return {
        "total_documents": total_docs,
        "problem_documents": problem_docs,
        "total_issues": total_issues,
        "issue_types": len(rows),
        "categories": rows,
        "after_problem_documents": after_problem_docs,
        "after_total_issues": after_total_issues,
    }


def record_issue_metrics(
    xlsx_path: Path,
    report_path: Path,
    docx_results: Optional[Sequence[Dict[str, Any]]] = None,
    pdf_results: Optional[Sequence[Dict[str, Any]]] = None,
) -> Optional[Dict[str, Any]]:
    """计算问题指标并写入检测报告的新工作表“问题统计”。"""
    report = _read_json(report_path)
    if report is None:
        LOG.warning("未找到检测报告，跳过问题指标统计: %s", report_path)
        return None
    metrics = issue_metrics(report, docx_results, pdf_results)
    LOG.info("问题指标：有问题文档 %d/%d，问题 %d 个，类型 %d 类",
             metrics["problem_documents"], metrics["total_documents"],
             metrics["total_issues"], metrics["issue_types"])
    for row in metrics["categories"]:
        LOG.info("  类型 %s（%s）：文档 %d 个，问题 %d 个",
                 row["category"], row["label"], row["documents"],
                 row["count"])

    workbook = _open_report_workbook(xlsx_path)
    if workbook is None:
        return metrics
    try:
        from openpyxl.styles import Font
        from openpyxl.utils import get_column_letter

        if ISSUE_METRICS_SHEET in workbook.sheetnames:
            del workbook[ISSUE_METRICS_SHEET]
        ws = workbook.create_sheet(ISSUE_METRICS_SHEET)
        bold = Font(bold=True)
        ws.append(["指标", "值"])
        for cell in ws[1]:
            cell.font = bold
        for name, value in (
            ("检测文件数（含压缩包成员）", metrics["total_documents"]),
            ("有问题文档数", metrics["problem_documents"]),
            ("问题总数", metrics["total_issues"]),
            ("问题类型数", metrics["issue_types"]),
        ):
            ws.append([name, value])
        ws.append([])
        ws.append([
            "问题类型", "问题说明", "涉及文档数", "问题数量",
            "处理后文档数", "处理后问题数", "已修复文档数", "已修复问题数",
            "已处置问题数", "剩余问题数",
        ])
        for cell in ws[ws.max_row]:
            cell.font = bold
        for row in metrics["categories"]:
            ws.append([
                row["category"], row["label"], row["documents"],
                row["count"], row["after_documents"], row["after_count"],
                row["fixed_documents"], row["fixed_count"],
                row["processed_count"], row["remaining_count"],
            ])
        for index, width in enumerate(
                (28, 24, 14, 12, 14, 14, 14, 14, 14, 14), start=1):
            ws.column_dimensions[get_column_letter(index)].width = width
        ws.freeze_panes = "A2"
    finally:
        _save_workbook(workbook, xlsx_path)
    return metrics


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def _validate_subdir(name: str, label: str) -> None:
    path = Path(name)
    if (not name or name in (".", "..") or path.name != name
            or path.drive or len(path.parts) != 1):
        raise SystemExit("%s 必须是输出根目录下的单一目录名: %r" % (label, name))


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=APP_NAME,
        description="先做文档质量检测（doc_check），再把问题文件抽取为 doc2pdf 的输入"
                    "并进行多模态预处理（doc2pdf --mode llm），用 doc2llm 把"
                    "doc2pdf 输出的 PDF 转为 Word、Excel 执行清理，最后按原始目录"
                    "结构整理处理后目录，并把最终路径写回检测报告。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例:\n"
            "  python workflow.py D:\\docs -r\n"
            "  python workflow.py D:\\docs -r -o D:\\wf_out --overwrite\n"
            "  python workflow.py D:\\docs -r -o D:\\wf_out --resume\n"
            "  python workflow.py a.docx b.pdf bundle.zip -o D:\\wf_out\n"
            "  python workflow.py D:\\docs -r -o D:\\wf_out --step check\n"
            "  python workflow.py D:\\docs -o D:\\wf_out --step pdf\n"
            "  python workflow.py -o D:\\wf_out --step llm\n"
            "  python workflow.py -o D:\\wf_out --step final\n"
        ),
    )
    parser.add_argument(
        "inputs", nargs="*",
        help="待处理文件或目录；--step final 可省略，--step llm 省略时使用 "
             "doc2pdf 输出目录",
    )
    parser.add_argument(
        "--step", default="all",
        choices=("all", "check", "pdf", "llm", "final"),
        help="只执行单个步骤：all=完整工作流（默认）；check=只做文档检测；"
             "pdf=只转 PDF；llm=只做 PDF 转 Word/Excel 清理；"
             "final=只整理处理后目录并回填最终路径",
    )
    parser.add_argument(
        "-o", "--outdir", default=DEFAULT_OUTDIR,
        help="工作流输出根目录（默认 ./%s），内部包含 ok/issues/unsupported/"
             "zipfile、%s、%s、%s、%s、%s" % (
                 DEFAULT_OUTDIR, INPUT_DIR_NAME, PDF_OUT_NAME,
                 LLM_OUT_NAME, LLM_WORK_NAME, FINAL_DIR_NAME),
    )
    parser.add_argument("-r", "--recursive", action="store_true",
                        help="递归处理子目录")
    parser.add_argument("--overwrite", action="store_true",
                        help="覆盖同名输出，否则自动追加序号")
    parser.add_argument("--resume", action="store_true",
                        help="出错续跑：读取 %s，跳过已完成的检测、转换与 "
                             "PDF 转 Word 步骤，只重试失败/未完成的文件" % STATE_NAME)
    parser.add_argument("--keep-temp", action="store_true",
                        help="保留转换用的临时目录，便于排查")
    parser.add_argument("--no-word-com", action="store_true",
                        help="doc_check 不调用 Word/WPS COM")
    check_group = parser.add_argument_group(
        "doc_check 检测项开关",
        "默认全部开启；用 --no-xxx 关闭对应检测项；"
        "--table-exists 默认关闭，需显式开启。")
    toggles = (
        ("heading", "检测标题被标成正文"),
        ("image", "检测图片（Word/PDF 图片、图片文件）"),
        ("table", "检测表格（总开关，关闭后忽略下面表格项）"),
        ("table_nested", "检测嵌套表格"),
        ("table_cross_page", "检测跨页表格"),
        ("table_unruled", "检测 PDF 无框线/疑似未检出表格"),
        ("scanned", "检测 PDF 扫描件"),
        ("landscape", "检测 PDF 横版页面"),
        ("excel_header", "检测 Excel 表头不在首行"),
        ("excel_merged", "检测 Excel 合并单元格"),
        ("ppt", "把 PPT 文件标记为有问题"),
    )
    for name, help_text in toggles:
        check_group.add_argument(
            "--" + name.replace("_", "-"), dest=name,
            action=argparse.BooleanOptionalAction, default=True,
            help=help_text)
    check_group.add_argument(
        "--table-exists", dest="table_exists",
        action=argparse.BooleanOptionalAction, default=False,
        help="检测是否存在表格（存在即标记为问题，默认关闭；"
             "DOCX 版本链处理需配合 --docx-table-format html_text）")
    check_group.add_argument(
        "--heading-rule-inference", dest="heading_rule_inference",
        action=argparse.BooleanOptionalAction, default=False,
        help="DOCX 无目录时启用纯规则标题识别与定级（默认关闭，"
             "检测与标题趟共用同一规则口径）")
    check_group.add_argument(
        "--real-format-detection", dest="real_format_detection",
        action=argparse.BooleanOptionalAction, default=None,
        help="启用四级真实格式识别并按真实类型路由（默认读 "
             "DOC2LLM_REAL_FORMAT_DETECTION 或关闭；同时传给 doc2pdf 与版本链）")
    parser.add_argument("--input-name", default=INPUT_DIR_NAME,
                        help="抽取的问题文件目录名（位于输出根目录，"
                             "默认 %s）" % INPUT_DIR_NAME)
    parser.add_argument("--pdf-name", default=PDF_OUT_NAME,
                        help="doc2pdf 输出目录名（位于输出根目录，"
                             "默认 %s）" % PDF_OUT_NAME)
    parser.add_argument("--docx-name", default=LLM_OUT_NAME,
                        help="doc2llm 输出目录名（位于输出根目录，Word 在其中的 "
                             "word/ 子目录，默认 %s）" % LLM_OUT_NAME)
    parser.add_argument("--llm-work-name", default=LLM_WORK_NAME,
                        help="doc2llm 批量运行目录名（位于输出根目录，"
                             "默认 %s）" % LLM_WORK_NAME)
    parser.add_argument("--final-name", default=FINAL_DIR_NAME,
                        help="按原始目录结构整理的处理后目录名（位于输出根目录，"
                             "默认 %s）" % FINAL_DIR_NAME)
    parser.add_argument("--docx-solver-name", default=DOCX_SOLVER_OUT_NAME,
                        help="DOCX 版本链输出目录名（位于输出根目录，"
                             "默认 %s）" % DOCX_SOLVER_OUT_NAME)
    parser.add_argument("--docx-solvers", action=argparse.BooleanOptionalAction,
                        default=None,
                        help="对检测出问题的问题 .docx 启用 DOCX 版本链处理"
                             "（默认读 DOC2LLM_DOCX_SOLVERS 或关闭；开启后 .docx 不再送入 doc2pdf，"
                             "其他问题文件保持原有链路）")
    parser.add_argument(
        "--docx-table-format", choices=("native", "html_text"),
        default=None,
        help="DOCX 版本链表格输出格式（默认读 DOC2LLM_TABLE_FORMAT 或 native；"
             "html_text 会把处理范围内表格替换为 HTML 文本段落，"
             "配合 --table-exists 可消除存在表格问题）")
    parser.add_argument("--pdf-version-chain", "--pdf-solvers",
                        dest="pdf_version_chain",
                        action=argparse.BooleanOptionalAction,
                        default=None,
                        help="对检测出问题的 .pdf 启用 PDF 版本链处理"
                             "（默认读 DOC2LLM_PDF_VERSION_CHAIN 或关闭；开启后 .pdf 不再送入 doc2pdf，"
                             "最终版本输出为 .docx）")
    parser.add_argument("--pdf-version-chain-name", "--pdf-solver-name",
                        dest="pdf_version_chain_name",
                        default=PDF_VERSION_OUT_NAME,
                        help="PDF 版本链输出目录名（位于输出根目录，"
                             "默认 %s）" % PDF_VERSION_OUT_NAME)
    parser.add_argument("--pdf-baseline", choices=("auto", "code", "model"),
                        default=None,
                        help="PDF 版本链基线模式（默认读取 "
                             "DOC2LLM_PDF_BASELINE 或 auto）")
    parser.add_argument("--pdf-relevel-b-pages",
                        action=argparse.BooleanOptionalAction,
                        default=None,
                        help="PDF v3 标题趟重定级 B 页标题，按目录定级并将"
                             "目录外 B 页标题降级为正文（默认读 DOC2LLM_RELEVEL_B_PAGES 或关闭）")
    parser.add_argument("--pdf-baseline-mineru",
                        action=argparse.BooleanOptionalAction,
                        default=None,
                        help="PDF B 类页启用 MinerU M 路径解析（默认读 DOC2LLM_PDF_BASELINE_MINERU 或关闭；"
                             "未开启时 B 页基线以整页图片占位）")
    parser.add_argument("--pdf-baseline-mineru-url", default=None,
                        help="MinerU 4.3 服务地址（基址或完整 /v1/tasks 地址，默认读 DOC2LLM_MINERU_URL）")
    parser.add_argument("--pdf-baseline-merge-paragraphs",
                        action=argparse.BooleanOptionalAction,
                        default=None,
                        help="合并 PDF 页内断行与跨页正文段并取消 Word 硬分页"
                             "（默认读 DOC2LLM_PDF_BASELINE_MERGE_PARAGRAPHS 或关闭）")
    parser.add_argument("--no-doc2llm", action="store_true",
                        help="跳过 doc2llm，仅执行 doc_check 与 doc2pdf")
    parser.add_argument("--llm-jobs", type=int, default=None,
                        help="doc2llm 并发 PDF 数（1~16），默认使用 doc2llm 缺省值")
    parser.add_argument("--merge-images", action=argparse.BooleanOptionalAction,
                        default=None,
                        help="doc2llm 目录输入时把同一目录下的图片合并为一个多页 "
                             "Word（默认读 DOC2LLM_MERGE_IMAGES 或关闭）")
    parser.add_argument("--image-heading-plan-b",
                        action=argparse.BooleanOptionalAction,
                        default=None,
                        help="图片输入启用方案 B 标题识别（视觉模型只转写，"
                             "目录优先、规则推断、灰区模型兜底；默认读取 "
                             "DOC2LLM_IMAGE_HEADING_PLAN_B，缺省开启）")
    parser.add_argument("--table-region-source",
                        choices=("auto", "model", "code"), default=None,
                        help="doc2llm 表格区域来源（默认 auto）；仅在开启表格拆分"
                             "（DOC2LLM_DECOMPOSE=true）时生效")
    parser.add_argument("--engine", default="auto",
                        help="doc2pdf 转换引擎（默认 auto）")
    parser.add_argument("--password", help="文档/压缩包密码")
    parser.add_argument("-v", "--verbose", action="store_true",
                        help="输出调试日志")
    return parser


def _check_argv(args: argparse.Namespace, outdir: Path) -> List[str]:
    argv = list(args.inputs)
    if args.recursive:
        argv.append("-r")
    argv += ["-o", str(outdir)]
    if args.overwrite:
        argv.append("--overwrite")
    if args.keep_temp:
        argv.append("--keep-temp")
    if args.no_word_com:
        argv.append("--no-word-com")
    for name, flag in CHECK_TOGGLES:
        if not getattr(args, name, True):
            argv.append("--" + flag)
    for name, flag in CHECK_OPT_IN_TOGGLES:
        enabled = (
            _real_format_detection_setting(args)
            if name == "real_format_detection"
            else bool(getattr(args, name, False))
        )
        if enabled:
            argv.append("--" + flag)
    if args.verbose:
        argv.append("-v")
    return argv


def _real_format_detection_setting(args: argparse.Namespace) -> bool:
    value = getattr(args, "real_format_detection", None)
    if value is not None:
        return bool(value)
    env_file = getattr(args, "env_file", None)
    return real_format_detection_enabled(
        env_file=Path(env_file).expanduser() if env_file else None
    )


def _check_settings(args: argparse.Namespace) -> Dict[str, bool]:
    settings = {name: bool(getattr(args, name, True))
                for name, _flag in CHECK_TOGGLES}
    settings.update({
        name: bool(getattr(args, name, False))
        for name, _flag in CHECK_OPT_IN_TOGGLES
    })
    settings["real_format_detection"] = _real_format_detection_setting(args)
    return settings


def _pdf_argv(args: argparse.Namespace, input_dir: Path,
              pdf_out: Path, overwrite: Optional[bool] = None) -> List[str]:
    # 输入目录是抽取后的文件树，始终递归；输出目录与之同级，避免与输入重叠
    argv = [str(input_dir), "-r", "-o", str(pdf_out), "--mode", "llm"]
    if overwrite is None:
        overwrite = bool(getattr(args, "overwrite", False))
    if overwrite:
        argv.append("--overwrite")
    if args.keep_temp:
        argv.append("--keep-temp")
    if args.engine:
        argv += ["--engine", args.engine]
    if args.password:
        argv += ["--password", args.password]
    if _real_format_detection_setting(args):
        argv.append("--real-format-detection")
    if args.verbose:
        argv.append("-v")
    return argv


def _llm_argv(args: argparse.Namespace, input_dir: Path,
              llm_out: Path, llm_work: Path) -> List[str]:
    # doc2pdf 输出保持相对层级，doc2llm 必须递归扫描；输出与运行目录分开。
    argv = [
        str(input_dir),
        "--output-dir", str(llm_out),
        "--workdir", str(llm_work),
        "--recursive",
    ]
    if getattr(args, "resume", False):
        argv.append("--resume")
    if args.llm_jobs is not None:
        if not 1 <= args.llm_jobs <= 16:
            raise SystemExit("--llm-jobs 取值范围为 1~16: %r" % args.llm_jobs)
        argv += ["-j", str(args.llm_jobs)]
    if getattr(args, "table_region_source", None):
        argv += ["--table-region-source", args.table_region_source]
    if bool(getattr(args, "merge_images", False)):
        argv.append("--merge-images")
    plan_b = getattr(args, "image_heading_plan_b", None)
    if plan_b is not None:
        argv.append(
            "--image-heading-plan-b" if plan_b else "--no-image-heading-plan-b"
        )
    if args.verbose:
        argv.append("-v")
    return argv


def run_doc2llm(args: argparse.Namespace, input_dir: Path,
                llm_out: Path, llm_work: Path,
                strict: bool = False) -> int:
    """以 doc2pdf 输出目录（或单个文件）为输入运行 doc2llm，返回退出码。

    ``strict`` 用于单步骤执行：输入缺失或没有可处理文件时返回 2，
    而不是像完整流水线那样静默跳过。
    """
    input_path = Path(input_dir)
    if input_path.is_file():
        from doc2llm.cli import main as doc2llm_main

        return doc2llm_main(_llm_argv(args, input_path, llm_out, llm_work))
    if not input_path.is_dir():
        if strict:
            LOG.error("doc2llm 输入目录不存在: %s", input_path)
            return 2
        LOG.info("doc2llm 输入目录不存在，跳过: %s", input_path)
        return 0
    from doc2llm.unified import discover_inputs

    pdfs, workbooks = discover_inputs(input_path, recursive=True)
    if not pdfs and not workbooks:
        if strict:
            LOG.error("doc2llm 输入目录中没有 PDF/图片/Excel: %s", input_path)
            return 2
        LOG.info("doc2llm 输入目录中没有 PDF/图片/Excel，跳过: %s", input_path)
        return 0
    from doc2llm.cli import main as doc2llm_main

    return doc2llm_main(_llm_argv(args, input_path, llm_out, llm_work))


def _pdf_step_argv(args: argparse.Namespace, inputs: Sequence[str],
                   pdf_out: Path) -> List[str]:
    """独立转 PDF 时直接使用命令行传入的多个输入。"""
    argv = [str(item) for item in inputs]
    if args.recursive:
        argv.append("-r")
    argv += ["-o", str(pdf_out), "--mode", "llm"]
    if args.overwrite:
        argv.append("--overwrite")
    if args.keep_temp:
        argv.append("--keep-temp")
    if args.engine:
        argv += ["--engine", args.engine]
    if args.password:
        argv += ["--password", args.password]
    if args.verbose:
        argv.append("-v")
    return argv


def _run_check_step(args: argparse.Namespace, outdir: Path, state_path: Path,
                    report_path: Path, state: Dict[str, Any],
                    single: bool = False) -> int:
    """执行（或在 --resume 时复用）doc_check，返回退出码。"""
    if not args.inputs:
        raise SystemExit("--step check 需要至少一个输入文件或目录")
    title = ("文档质量检测（doc_check）" if single
             else "步骤 1/4：文档质量检测（doc_check）")

    check_flags = {
        "version": doc_check.__version__,
        "no_word_com": bool(args.no_word_com),
        "checks": _check_settings(args),
    }
    check_fingerprint = _inputs_fingerprint(
        args.inputs, args.recursive, outdir, check_flags)
    check_state = state.get("doc_check") or {}
    reuse_check = (
        args.resume
        and check_state.get("status") == "done"
        and check_state.get("fingerprint") == check_fingerprint
        and report_path.is_file()
        and (outdir / REPORT_XLSX_NAME).is_file()
        and all((outdir / name).is_dir() for name in doc_check.STATUS_DIRS)
    )
    if reuse_check:
        LOG.info("=== %s已完成，跳过 ===", title)
        rc = int(check_state.get("rc") or 0)
    else:
        LOG.info("=== %s ===", title)
        rc = doc_check.main(_check_argv(args, outdir))
        state["doc_check"] = {
            "status": "done" if rc == 0 else "failed",
            "fingerprint": check_fingerprint,
            "rc": rc,
            "finished_at": _now(),
        }
        _save_state(state_path, state)
    if rc != 0:
        LOG.error("doc_check 检测失败（返回码 %d），工作流终止", rc)
        return rc
    if not report_path.is_file():
        LOG.error("未找到检测报告: %s", report_path)
        return 2
    return 0


def _run_doc2pdf_step(args: argparse.Namespace, outdir: Path,
                      input_dir: Path, pdf_out: Path,
                      state: Dict[str, Any], state_path: Path,
                      total: Optional[int] = None) -> int:
    """执行 doc2pdf（支持 --resume 的待处理文件续跑），返回退出码。"""
    from doc2pdf.cli import main as doc2pdf_main

    settings = _doc2pdf_settings(args)
    if total is None:
        total = sum(1 for item in input_dir.rglob("*") if item.is_file())
    pending = (_pending_doc2pdf(input_dir, pdf_out, state, settings)
               if args.resume else None)
    if args.resume and not pending:
        LOG.info("断点续跑：doc2pdf 已完成全部文件，跳过转换")
        pdf_rc = 0
    elif args.resume:
        LOG.info("断点续跑：doc2pdf 待处理 %d/%d 个文件", len(pending), total)
        staging_in = outdir / RESUME_INPUT_NAME
        staging_out = outdir / RESUME_OUTPUT_NAME
        manifest_path = pdf_out / "manifest.json"
        old_manifest = _read_json(manifest_path)
        _prepare_resume_input(pending, staging_in)
        if staging_out.exists():
            shutil.rmtree(staging_out, ignore_errors=True)
        try:
            pdf_rc = doc2pdf_main(
                _pdf_argv(args, staging_in, staging_out, overwrite=True))
            _merge_doc2pdf_manifest(
                pdf_out, old_manifest, staging_in, input_dir, staging_out)
        finally:
            shutil.rmtree(staging_in, ignore_errors=True)
            shutil.rmtree(staging_out, ignore_errors=True)
        _record_doc2pdf_state(state, input_dir, pdf_out, settings)
        _save_state(state_path, state)
    else:
        pdf_rc = doc2pdf_main(_pdf_argv(args, input_dir, pdf_out))
        _record_doc2pdf_state(state, input_dir, pdf_out, settings)
        _save_state(state_path, state)

    LOG.info("doc2pdf 输出目录: %s（返回码 %d）", pdf_out, pdf_rc)
    return pdf_rc


def _run_pdf_step(args: argparse.Namespace, outdir: Path,
                  state_path: Path, report_path: Path) -> int:
    """只执行转 PDF。

    - 显式传入输入时，直接把这些文件/目录交给 doc2pdf（独立转换，
      不读检测报告，也不更新报告/续跑状态）；
    - 未传输入时，按检测报告重建 ``doc2pdf_input`` 并回填报告。
    """
    from doc2pdf.cli import main as doc2pdf_main

    pdf_out = outdir / args.pdf_name
    if args.inputs:
        LOG.info("=== 转 PDF（doc2pdf --mode llm，独立输入）===")
        LOG.info("独立输入模式不回填检测报告，也不写入 doc2pdf 续跑状态")
        return doc2pdf_main(_pdf_step_argv(args, args.inputs, pdf_out))

    if not report_path.is_file():
        raise SystemExit("--step pdf 未提供输入，且找不到检测报告: %s"
                         % report_path)
    input_dir = outdir / args.input_name
    if input_dir.exists():
        LOG.info("清理旧的输入目录: %s", input_dir)
        shutil.rmtree(input_dir, ignore_errors=True)
    input_dir.mkdir(parents=True, exist_ok=True)

    report = json.loads(report_path.read_text(encoding="utf-8"))
    input_index = _report_input_index(report)
    state = load_state(state_path, True)
    pdf_enabled = bool(getattr(args, "pdf_version_chain", False))
    top_files, member_files = prepare_input_dir(
        outdir / "issues", report_path, input_dir, input_index,
        skip_pdf=pdf_enabled, skip_images=True)
    total = top_files + member_files
    image_inputs = _direct_image_inputs(input_index)
    xlsx_path = outdir / REPORT_XLSX_NAME
    if pdf_enabled:
        LOG.info("=== PDF 版本链处理（--pdf-version-chain）===")
        pdf_results = _run_pdf_solvers_step(
            args, outdir, report_path, state, state_path)
        LOG.info("PDF 版本链输出目录: %s（问题文档 %d 个）",
                 outdir / args.pdf_version_chain_name, len(pdf_results))
        if xlsx_path.is_file():
            record_pdf_solver_results(xlsx_path, pdf_results)
    if total == 0:
        LOG.warning("检测报告中没有需要转换的问题文件，跳过 doc2pdf")
        _sync_direct_images(image_inputs, pdf_out)
        if image_inputs and xlsx_path.is_file():
            record_doc2pdf_results(xlsx_path, pdf_out, input_dir, input_index)
        _record_doc2pdf_state(
            state, input_dir, pdf_out, _doc2pdf_settings(args))
        _save_state(state_path, state)
        return 0

    LOG.info("=== 转 PDF（doc2pdf --mode llm）===")
    pdf_rc = _run_doc2pdf_step(
        args, outdir, input_dir, pdf_out, state, state_path, total)
    _sync_direct_images(image_inputs, pdf_out)
    if xlsx_path.is_file():
        record_doc2pdf_results(xlsx_path, pdf_out, input_dir, input_index)
        LOG.info("已回填 doc2pdf 执行结果: %s", xlsx_path)
    else:
        LOG.warning("未找到 Excel 检测报告，跳过 doc2pdf 结果回填: %s",
                    xlsx_path)
    return pdf_rc


def _manifest_sources(pdf_out: Path) -> List[str]:
    manifest = _read_json(Path(pdf_out) / "manifest.json")
    if manifest is None:
        return []
    sources: List[str] = []
    for key in ("artifacts", "errors", "skipped"):
        for item in manifest.get(key) or []:
            source = item.get("source")
            if source:
                sources.append(str(source))
    return sources


def _backfill_llm_results(args: argparse.Namespace, outdir: Path,
                          report_path: Path) -> None:
    """把单步骤 doc2llm 的结果回填到检测报告。"""
    xlsx_path = outdir / REPORT_XLSX_NAME
    if not xlsx_path.is_file():
        LOG.warning("未找到 Excel 检测报告，跳过 doc2llm 结果回填: %s",
                    xlsx_path)
        return
    if not report_path.is_file():
        LOG.warning("未找到检测报告 JSON，跳过 doc2llm 结果回填: %s",
                    report_path)
        return

    pdf_out = outdir / args.pdf_name
    input_dir = outdir / args.input_name
    sources = _manifest_sources(pdf_out)
    direct_images = _read_direct_image_manifest(pdf_out) or {}
    input_root = Path(input_dir).resolve()
    if not sources and not direct_images:
        LOG.warning("doc2pdf 输入与检测报告抽取目录不一致，"
                    "跳过 doc2llm 结果回填")
        return
    if any(
            _relative_source(source, input_root) is None
            for source in sources):
        LOG.warning("doc2pdf 输入与检测报告抽取目录不一致，"
                    "跳过 doc2llm 结果回填")
        return

    report = json.loads(report_path.read_text(encoding="utf-8"))
    input_index = _report_input_index(report)
    if direct_images:
        report_sources = {_norm_key(path) for path in input_index.values()}
        if any(_norm_key(source) not in report_sources
               for source in direct_images.values()):
            LOG.warning("直通图片与检测报告源文件不一致，"
                        "跳过 doc2llm 结果回填")
            return
    output_map = record_doc2pdf_results(
        xlsx_path, pdf_out, input_dir, input_index)
    record_doc2llm_results(
        xlsx_path, outdir / args.llm_work_name,
        output_map, outdir / args.docx_name)
    LOG.info("已回填 doc2llm 执行结果: %s", xlsx_path)


def _run_llm_step(args: argparse.Namespace, outdir: Path,
                  state_path: Path, report_path: Path) -> int:
    """只执行 PDF 转 Word / Excel 清理。"""
    if len(args.inputs) > 1:
        raise SystemExit("--step llm 只接受一个输入文件或目录")
    input_path = Path(args.inputs[0]) if args.inputs else outdir / args.pdf_name
    LOG.info("=== PDF 转 Word 与 Excel 清理（doc2llm）===")
    rc = run_doc2llm(
        args, input_path, outdir / args.docx_name,
        outdir / args.llm_work_name, strict=True)

    if (outdir / args.llm_work_name / "batch_summary.json").is_file():
        chain_input = (outdir / args.pdf_name).resolve()
        if Path(input_path).resolve() == chain_input:
            _backfill_llm_results(args, outdir, report_path)
        else:
            LOG.info("独立输入模式不回填检测报告: %s", input_path)
    else:
        LOG.warning("未生成 doc2llm 批次结果，跳过检测报告回填")

    state = load_state(state_path, True)
    complete_root = (
        input_path if input_path.is_dir() else outdir / args.pdf_name)
    state["doc2llm"] = {
        "status": "done" if rc == 0 else "failed",
        "rc": rc,
        "complete": bool(rc == 0 and _doc2llm_complete(
            complete_root, outdir / args.llm_work_name,
            outdir / args.docx_name)),
        "finished_at": _now(),
    }
    _save_state(state_path, state)
    return rc


def _run_final_step(args: argparse.Namespace, outdir: Path,
                    state_path: Path, report_path: Path) -> int:
    """只按检测报告重建 final_output 并回填最终路径。"""
    if not report_path.is_file():
        LOG.error("未找到检测报告，无法整理处理后目录: %s", report_path)
        return 2
    report = json.loads(report_path.read_text(encoding="utf-8"))
    input_index = _report_input_index(report)
    state = load_state(state_path, True)
    docx_results = _docx_state_results(state)
    if docx_results is None and getattr(args, "docx_solvers", False):
        docx_results = _discover_docx_results(
            outdir / args.docx_solver_name)
    pdf_results = _pdf_state_results(state)
    if pdf_results is None and getattr(args, "pdf_version_chain", False):
        pdf_results = _discover_pdf_results(
            outdir / args.pdf_version_chain_name)
    final_map = build_final_output(
        report_path, outdir / args.final_name, outdir / args.pdf_name,
        outdir / args.llm_work_name, outdir / args.input_name, input_index,
        docx_outputs=_docx_outputs_map(docx_results) if docx_results else None,
        pdf_outputs=_pdf_outputs_map(pdf_results) if pdf_results else None)
    xlsx_path = outdir / REPORT_XLSX_NAME
    if docx_results is not None:
        record_docx_solver_results(xlsx_path, docx_results)
    if pdf_results is not None:
        record_pdf_solver_results(xlsx_path, pdf_results)
    record_final_paths(xlsx_path, final_map)
    record_issue_metrics(
        xlsx_path, report_path, docx_results=docx_results,
        pdf_results=pdf_results)
    state["final"] = {"status": "done", "finished_at": _now()}
    _save_state(state_path, state)
    if xlsx_path.is_file():
        LOG.info("最终路径已写入检测报告: %s", xlsx_path)
    else:
        LOG.warning("未找到 Excel 检测报告，最终路径未回填: %s", xlsx_path)
    return 0


def _apply_solver_chain_env_defaults(
    args: argparse.Namespace,
    env_file: Optional[Path] = None,
) -> argparse.Namespace:
    lookup = EnvLookup(env_file)
    for attr, env_name in (
        ("docx_solvers", "DOC2LLM_DOCX_SOLVERS"),
        ("pdf_version_chain", "DOC2LLM_PDF_VERSION_CHAIN"),
        ("merge_images", "DOC2LLM_MERGE_IMAGES"),
    ):
        if getattr(args, attr, None) is not None:
            continue
        raw = lookup.env_text((env_name,))
        setattr(
            args,
            attr,
            False if raw is None else parse_bool(raw, env_name),
        )
    return args


def main(argv: Optional[Sequence[str]] = None) -> int:
    # 冻结为 exe 后，doc2llm 的 ProcessPoolExecutor(spawn) 需要它来启动子进程；
    # 源码运行时该调用是空操作。
    multiprocessing.freeze_support()
    args = build_parser().parse_args(argv)
    try:
        _apply_solver_chain_env_defaults(args)
    except ConfigError as exc:
        raise SystemExit(str(exc)) from exc
    doc_check.setup_logging(args.verbose)

    outdir = Path(args.outdir).expanduser().resolve()
    _validate_subdir(args.input_name, "--input-name")
    _validate_subdir(args.pdf_name, "--pdf-name")
    _validate_subdir(args.docx_name, "--docx-name")
    _validate_subdir(args.llm_work_name, "--llm-work-name")
    _validate_subdir(args.final_name, "--final-name")
    _validate_subdir(args.docx_solver_name, "--docx-solver-name")
    _validate_subdir(args.pdf_version_chain_name,
                     "--pdf-version-chain-name")
    names = {
        "--input-name": args.input_name,
        "--pdf-name": args.pdf_name,
        "--docx-name": args.docx_name,
        "--llm-work-name": args.llm_work_name,
        "--final-name": args.final_name,
        "--docx-solver-name": args.docx_solver_name,
        "--pdf-version-chain-name": args.pdf_version_chain_name,
    }
    if len(set(names.values())) != len(names):
        raise SystemExit("输出子目录名不能重复: %s" % names)
    reserved = set(doc_check.STATUS_DIRS) | {"zipfile"}
    for label, name in names.items():
        if name in reserved:
            raise SystemExit("%s 不能使用 doc_check 的输出目录名: %r"
                             % (label, name))
    outdir.mkdir(parents=True, exist_ok=True)
    state_path = outdir / STATE_NAME
    report_path = outdir / "inspection_report.json"
    step = getattr(args, "step", "all")

    # 单步骤执行
    if step == "check":
        state = load_state(state_path, True)
        return _run_check_step(
            args, outdir, state_path, report_path, state, single=True)
    if step == "pdf":
        return _run_pdf_step(args, outdir, state_path, report_path)
    if step == "llm":
        return _run_llm_step(args, outdir, state_path, report_path)
    if step == "final":
        return _run_final_step(args, outdir, state_path, report_path)
    if not args.inputs:
        raise SystemExit("完整工作流需要至少一个输入文件或目录")

    # 完整工作流
    state = load_state(state_path, args.resume)
    rc = _run_check_step(args, outdir, state_path, report_path, state)
    if rc != 0:
        return rc

    # 步骤 2：组装 doc2pdf 输入目录
    input_dir = outdir / args.input_name
    pdf_out = outdir / args.pdf_name
    llm_out = outdir / args.docx_name
    llm_work = outdir / args.llm_work_name
    final_dir = outdir / args.final_name
    xlsx_path = outdir / REPORT_XLSX_NAME
    if input_dir.exists():
        LOG.info("清理旧的输入目录: %s", input_dir)
        shutil.rmtree(input_dir, ignore_errors=True)
    input_dir.mkdir(parents=True, exist_ok=True)

    input_index: Dict[str, Path] = {}
    docx_enabled = bool(getattr(args, "docx_solvers", False))
    pdf_enabled = bool(getattr(args, "pdf_version_chain", False))
    top_files, member_files = prepare_input_dir(
        outdir / "issues", report_path, input_dir, input_index,
        skip_docx=docx_enabled, skip_pdf=pdf_enabled, skip_images=True)
    total = top_files + member_files
    image_inputs = _direct_image_inputs(input_index)

    docx_results: Optional[List[Dict[str, Any]]] = None
    if docx_enabled:
        LOG.info("=== DOCX 版本链处理（--docx-solvers）===")
        docx_results = _run_docx_solvers_step(
            args, outdir, report_path, state, state_path)
        LOG.info("DOCX 版本链输出目录: %s（问题文档 %d 个）",
                 outdir / args.docx_solver_name, len(docx_results))

    pdf_results: Optional[List[Dict[str, Any]]] = None
    if pdf_enabled:
        LOG.info("=== PDF 版本链处理（--pdf-version-chain）===")
        pdf_results = _run_pdf_solvers_step(
            args, outdir, report_path, state, state_path)
        LOG.info("PDF 版本链输出目录: %s（问题文档 %d 个）",
                 outdir / args.pdf_version_chain_name, len(pdf_results))

    def finalize_results() -> None:
        if docx_results is not None:
            record_docx_solver_results(xlsx_path, docx_results)
        if pdf_results is not None:
            record_pdf_solver_results(xlsx_path, pdf_results)
        final_map = build_final_output(
            report_path, final_dir, pdf_out, llm_work, input_dir, input_index,
            docx_outputs=(_docx_outputs_map(docx_results)
                          if docx_results is not None else None),
            pdf_outputs=(_pdf_outputs_map(pdf_results)
                         if pdf_results is not None else None))
        record_final_paths(xlsx_path, final_map)
        record_issue_metrics(
            xlsx_path, report_path, docx_results=docx_results,
            pdf_results=pdf_results)
        state["final"] = {"status": "done", "finished_at": _now()}
        _save_state(state_path, state)
        LOG.info("最终路径已写入检测报告: %s", xlsx_path)

    if total == 0 and not image_inputs:
        if docx_results or pdf_results:
            LOG.info("其余问题文件无需进入 doc2pdf，仅整理正常/不支持文件")
        else:
            LOG.warning("未从 issues/ 或压缩包中找到需要转换的问题文件，"
                        "仅整理正常/不支持文件")
        _sync_direct_images({}, pdf_out)
        finalize_results()
        return 0
    LOG.info("doc2pdf 输入目录: %s", input_dir)
    LOG.info("  抽取问题文件：issues 顶层 %d 个，压缩包内成员 %d 个，"
             "共 %d 个；图片直通 %d 个",
             top_files, member_files, total, len(image_inputs))

    # 步骤 3：doc2pdf 预处理（续跑时只转换失败/未完成的文件）
    if total == 0:
        LOG.info("=== 步骤 2/4：仅有图片，跳过 doc2pdf 预处理 ===")
        pdf_rc = 0
        _sync_direct_images(image_inputs, pdf_out)
        _record_doc2pdf_state(
            state, input_dir, pdf_out, _doc2pdf_settings(args))
        _save_state(state_path, state)
    else:
        LOG.info("=== 步骤 2/4：多模态预处理（doc2pdf --mode llm）===")
        pdf_rc = _run_doc2pdf_step(
            args, outdir, input_dir, pdf_out, state, state_path, total)
        _sync_direct_images(image_inputs, pdf_out)
    output_map = record_doc2pdf_results(
        xlsx_path, pdf_out, input_dir, input_index)
    LOG.info("已回填 doc2pdf 执行结果: %s", xlsx_path)
    if pdf_rc != 0:
        record_doc2llm_results(xlsx_path, llm_work, output_map, llm_out)
        finalize_results()
        LOG.error("doc2pdf 处理失败（返回码 %d），工作流终止", pdf_rc)
        return pdf_rc

    # 步骤 4：doc2llm 把 doc2pdf 输出的 PDF 转为 Word
    if args.no_doc2llm:
        record_doc2llm_results(xlsx_path, llm_work, output_map, llm_out)
        finalize_results()
        LOG.info("已指定 --no-doc2llm，跳过 PDF 转 Word；结果已回填")
        return 0
    LOG.info("=== 步骤 3/4：PDF 转 Word 与 Excel 清理（doc2llm）===")
    llm_complete = (args.resume
                    and _doc2llm_complete(pdf_out, llm_work, llm_out))
    if llm_complete:
        LOG.info("断点续跑：doc2llm 已完成全部文件，跳过")
        llm_rc = 0
    else:
        llm_rc = run_doc2llm(args, pdf_out, llm_out, llm_work)
    record_doc2llm_results(xlsx_path, llm_work, output_map, llm_out)
    state["doc2llm"] = {
        "status": "done" if llm_rc == 0 else "failed",
        "rc": llm_rc,
        "complete": _doc2llm_complete(pdf_out, llm_work, llm_out),
        "finished_at": _now(),
    }
    _save_state(state_path, state)
    LOG.info("已回填 doc2llm 执行结果: %s", xlsx_path)
    LOG.info("doc2llm 输出目录: %s（Word 在 word/ 子目录，返回码 %d）",
             llm_out, llm_rc)
    LOG.info("=== 步骤 4/4：整理处理后目录 ===")
    finalize_results()
    return llm_rc


if __name__ == "__main__":
    sys.exit(main())
