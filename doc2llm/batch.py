from __future__ import annotations

import multiprocessing
import re
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Mapping, Optional, Sequence, Tuple

from doc2llm.config import Config
from doc2llm.formats import is_image_path
from doc2llm.fsutil import ensure_within
from doc2llm.logger import force_utf8_stdio, get_logger
from doc2llm.pipeline import Pipeline

log = get_logger()

_SAFE_NAME_RE = re.compile(r"[^\w.\-]+", re.UNICODE)
_NATURAL_RE = re.compile(r"(\d+)")


@dataclass(frozen=True)
class BatchItem:
    source: Path
    relative_source: Path
    workdir: Path
    output_path: Optional[Path]
    input_paths: Tuple[Path, ...] = ()
    member_relatives: Tuple[str, ...] = ()
    relative_output: Optional[Path] = None
    kind: str = "file"


def _natural_key(value: str) -> Tuple[Tuple[int, object], ...]:
    return tuple(
        (0, int(part)) if part.isdigit() else (1, part.lower())
        for part in _NATURAL_RE.split(value)
        if part
    )


def _plan_units(
    pdfs: Sequence[Path],
    root_abs: Path,
    merge_images: bool,
) -> List[Tuple[str, List[Tuple[Path, Path]]]]:
    """把输入拆成独立 PDF/文件与同目录图片组，保持稳定顺序。"""
    units: List[Tuple[str, List[Tuple[Path, Path]]]] = []
    grouped: Dict[Path, List[Tuple[Path, Path]]] = {}
    for pdf in pdfs:
        source = Path(pdf).resolve()
        try:
            relative = source.relative_to(root_abs)
        except ValueError:
            relative = Path(source.name)
        if merge_images and is_image_path(source):
            grouped.setdefault(relative.parent, []).append((source, relative))
        else:
            units.append(("file", [(source, relative)]))

    for parent in sorted(grouped, key=lambda item: _natural_key(item.as_posix())):
        members = sorted(
            grouped[parent],
            key=lambda pair: _natural_key(pair[1].as_posix()),
        )
        units.append(("image_group", members))

    units.sort(
        key=lambda unit: _natural_key(unit[1][0][1].as_posix())
    )
    return units


def default_batch_root(input_dir: Path) -> Path:
    name = _SAFE_NAME_RE.sub("_", Path(input_dir).resolve().name).strip("_") or "batch"
    return Path(".doc2llm") / f"_batch_{name}"


def resolve_batch_root(input_dir: Path, workdir: Optional[Path] = None) -> Path:
    """Resolve the batch root, keeping the implicit default under cwd."""
    if workdir is not None:
        return Path(workdir).expanduser().resolve(strict=False)
    return ensure_within(default_batch_root(input_dir), Path.cwd())


def plan_batch_items(
    pdfs: Sequence[Path],
    input_root: Path,
    batch_root: Path,
    output_dir: Optional[Path] = None,
    *,
    merge_images: bool = False,
) -> List[BatchItem]:
    root_abs = Path(input_root).resolve()
    batch_abs = Path(batch_root).expanduser().resolve()
    output_abs = (
        Path(output_dir).expanduser().resolve() if output_dir is not None else None
    )

    items: List[BatchItem] = []
    used_workdirs = set()
    used_outputs = set()
    for kind, members in _plan_units(pdfs, root_abs, merge_images):
        source, relative = members[0]
        member_relatives = tuple(
            rel.as_posix() for _source, rel in members
        )
        input_paths = (
            tuple(member_source for member_source, _rel in members)
            if kind == "image_group"
            else ()
        )
        if kind == "image_group":
            parent = relative.parent
            stem_source = parent if parent != Path(".") else Path(root_abs.name)
            group_stem = _SAFE_NAME_RE.sub(
                "_", stem_source.name
            ).strip("_") or "images"
            output_candidate = (
                parent / f"{group_stem}.docx"
                if parent != Path(".")
                else Path(f"{group_stem}.docx")
            )
            workdir_base = batch_abs / output_candidate.with_suffix("")
        else:
            output_candidate = relative.with_suffix(".docx")
            workdir_base = batch_abs / relative.with_suffix("")

        workdir = ensure_within(workdir_base, batch_abs)
        candidate = workdir
        suffix = 2
        while candidate in used_workdirs:
            candidate = workdir.with_name(f"{workdir.name}-{suffix}")
            suffix += 1
        used_workdirs.add(candidate)

        output_path = None
        relative_output = None
        if output_abs is not None:
            suffix = 2
            while (output_abs / output_candidate) in used_outputs:
                output_candidate = output_candidate.with_name(
                    f"{output_candidate.stem}-{suffix}{output_candidate.suffix}"
                )
                suffix += 1
            used_outputs.add(output_abs / output_candidate)
            relative_output = output_candidate
            output_path = ensure_within(
                output_abs / output_candidate,
                output_abs,
            )
        items.append(
            BatchItem(
                source=source,
                relative_source=relative,
                workdir=candidate,
                output_path=output_path,
                input_paths=input_paths,
                member_relatives=member_relatives if kind == "image_group" else (),
                relative_output=relative_output,
                kind=kind,
            )
        )
    return items


def _run_one(task: Mapping[str, object]) -> dict:
    force_utf8_stdio()
    started = time.perf_counter()
    source = Path(str(task["source"]))
    options = dict(task["options"])  # type: ignore[arg-type]
    split_dir = options.get("split_output_dir")
    if split_dir is not None:
        relative = Path(str(task["relative_source"])).with_suffix("")
        options["split_output_dir"] = Path(str(split_dir)) / relative
    try:
        cfg = Config(
            pdf_path=source,
            output_path=task.get("output_path"),
            workdir=task.get("workdir"),
            input_paths=tuple(
                Path(str(item)) for item in task.get("input_paths") or ()
            ),
            **options,
        )
        result = Pipeline(cfg).run()
        payload = {
            "source": str(task["relative_source"]),
            "status": "ok",
            "workdir": str(result.workdir),
            "document_json": str(result.document_json) if result.document_json else None,
            "docx": str(result.docx) if result.docx else None,
            "summary_json": str(result.summary_json) if result.summary_json else None,
            "split_docs": [str(path) for path in result.split_docs],
            "duration_seconds": round(time.perf_counter() - started, 2),
        }
    except Exception as exc:
        payload = {
            "source": str(task["relative_source"]),
            "source_path": str(source),
            "status": "failed",
            "error": f"{type(exc).__name__}: {exc}",
            "duration_seconds": round(time.perf_counter() - started, 2),
        }
    if task.get("kind") == "image_group":
        payload["kind"] = "image_group"
        payload["members"] = list(task.get("members") or [])
    if task.get("relative_output"):
        payload["relative_output"] = str(task["relative_output"])
    return payload


def run_batch(
    items: Sequence[BatchItem],
    options: Mapping[str, object],
    jobs: int = 3,
) -> List[dict]:
    if not items:
        return []
    workers = max(1, min(jobs, len(items)))
    tasks = [
        {
            "source": str(item.source),
            "relative_source": item.relative_source.as_posix(),
            "workdir": str(item.workdir),
            "output_path": str(item.output_path) if item.output_path else None,
            "input_paths": [str(path) for path in item.input_paths],
            "members": list(item.member_relatives),
            "relative_output": (
                str(item.relative_output)
                if item.relative_output is not None
                else None
            ),
            "kind": item.kind,
            "options": dict(options),
        }
        for item in items
    ]

    results: List[dict] = []
    context = multiprocessing.get_context("spawn")
    with ProcessPoolExecutor(max_workers=workers, mp_context=context) as executor:
        futures = {executor.submit(_run_one, task): task for task in tasks}
        for future in as_completed(futures):
            task = futures[future]
            try:
                result = future.result()
            except Exception as exc:
                result = {
                    "source": str(task["relative_source"]),
                    "source_path": str(task["source"]),
                    "status": "failed",
                    "error": f"{type(exc).__name__}: {exc}",
                    "duration_seconds": 0.0,
                }
                if task.get("kind") == "image_group":
                    result["kind"] = "image_group"
                    result["members"] = list(task.get("members") or [])
                if task.get("relative_output"):
                    result["relative_output"] = str(task["relative_output"])
            results.append(result)
            if result["status"] == "ok":
                log.info("批量完成: {}", result["source"])
            else:
                log.error("批量失败: {}（{}）", result["source"], result.get("error", ""))
    results.sort(key=lambda item: str(item["source"]).lower())
    return results
