from __future__ import annotations

import multiprocessing
import re
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import List, Mapping, Optional, Sequence

from doc2llm.config import Config
from doc2llm.fsutil import ensure_within
from doc2llm.logger import force_utf8_stdio, get_logger
from doc2llm.pipeline import Pipeline

log = get_logger()

_SAFE_NAME_RE = re.compile(r"[^\w.\-]+", re.UNICODE)


@dataclass(frozen=True)
class BatchItem:
    source: Path
    relative_source: Path
    workdir: Path
    output_path: Optional[Path]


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
) -> List[BatchItem]:
    root_abs = Path(input_root).resolve()
    batch_abs = Path(batch_root).expanduser().resolve()
    output_abs = (
        Path(output_dir).expanduser().resolve() if output_dir is not None else None
    )

    items: List[BatchItem] = []
    used_workdirs = set()
    for pdf in pdfs:
        source = Path(pdf).resolve()
        try:
            relative = source.relative_to(root_abs)
        except ValueError:
            relative = Path(source.name)

        workdir = ensure_within(batch_abs / relative.with_suffix(""), batch_abs)
        candidate = workdir
        suffix = 2
        while candidate in used_workdirs:
            candidate = workdir.with_name(f"{workdir.name}-{suffix}")
            suffix += 1
        used_workdirs.add(candidate)

        output_path = (
            ensure_within(
                output_abs / relative.with_suffix(".docx"),
                output_abs,
            )
            if output_abs is not None
            else None
        )
        items.append(
            BatchItem(
                source=source,
                relative_source=relative,
                workdir=candidate,
                output_path=output_path,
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
            **options,
        )
        result = Pipeline(cfg).run()
        return {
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
        return {
            "source": str(task["relative_source"]),
            "source_path": str(source),
            "status": "failed",
            "error": f"{type(exc).__name__}: {exc}",
            "duration_seconds": round(time.perf_counter() - started, 2),
        }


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
            results.append(result)
            if result["status"] == "ok":
                log.info("批量完成: {}", result["source"])
            else:
                log.error("批量失败: {}（{}）", result["source"], result.get("error", ""))
    results.sort(key=lambda item: str(item["source"]).lower())
    return results
