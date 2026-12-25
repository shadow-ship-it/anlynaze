from __future__ import annotations

import dataclasses
import hashlib
import logging
import os
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence

from .addressing import assign_baseline_ids, inherit_element_ids
from .errors import FileParserError, OutputExistsError
from .layout import OutputLayout, write_json_atomic
from .manifest import ManifestStore
from .models import (
    BaselineResult,
    CheckReport,
    ElementRecord,
    PassResult,
    QualityGateResult,
    VersionChainResult,
    VersionRecord,
)
from .passes import PassContext
from .protocols import DocumentCodec, ModelClient, Rechecker, Renderer
from .report import build_report, problem_stats

LOGGER = logging.getLogger(__name__)


def _now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _config_snapshot(config: Any) -> Dict[str, Any]:
    if config is None:
        return {}
    if hasattr(config, "to_dict"):
        try:
            snapshot = config.to_dict()
            if isinstance(snapshot, dict):
                return snapshot
        except Exception:
            pass
    if dataclasses.is_dataclass(config):
        try:
            return dataclasses.asdict(config)
        except Exception:
            pass
    return {"repr": repr(config)}


class VersionChainEngine:
    """版本链编排：v0 基线 → 按能力位调度各趟 → 复查/质量门 → manifest/报告。"""

    def __init__(
        self,
        source: Path,
        check_report: CheckReport,
        config: Any,
        *,
        out_dir: Path,
        passes: Sequence[Any],
        codec: Optional[DocumentCodec] = None,
        rechecker: Optional[Rechecker] = None,
        model_client: Optional[ModelClient] = None,
        renderer: Optional[Renderer] = None,
        per_source_subdir: bool = True,
        resume_from: Optional[str] = None,
        baseline_builder: Optional[Callable[..., Any]] = None,
        clock: Optional[Callable[[], str]] = None,
    ) -> None:
        self.source = Path(source).expanduser().resolve()
        if not self.source.is_file():
            raise FileParserError(f"源文件不存在: {self.source}")
        if not isinstance(check_report, CheckReport):
            raise FileParserError("check_report 必须是 CheckReport")
        self.initial_report = check_report
        self.config = config
        self.out_dir = Path(out_dir).expanduser()
        self.passes = list(passes)
        self._validate_passes()
        self.codec = codec
        self.rechecker = rechecker
        self.model_client = model_client
        self.renderer = renderer
        self.resume_from = resume_from
        self.baseline_builder = baseline_builder
        self._clock = clock or _now_iso
        self.recheck_enabled = bool(
            getattr(config, "recheck_enabled", True)
        )
        if self.recheck_enabled and rechecker is None:
            raise FileParserError(
                "recheck_enabled=True 时必须提供 rechecker（可注入假复查器）"
            )
        self.layout = OutputLayout(
            self.out_dir, self.source, per_source_subdir=per_source_subdir
        )
        self._source_sha256 = _sha256_file(self.source)

    def _validate_passes(self) -> None:
        names = set()
        slots = set()
        for pass_obj in self.passes:
            name = getattr(pass_obj, "name", "")
            slot = getattr(pass_obj, "version_id", "")
            if not name:
                raise FileParserError(
                    f"处理趟缺少 name: {type(pass_obj).__name__}"
                )
            if not slot:
                raise FileParserError(f"处理趟 {name} 缺少 version_id")
            if name in names:
                raise FileParserError(f"处理趟 name 重复: {name}")
            if slot in slots:
                raise FileParserError(f"处理趟 version_id 重复: {slot}")
            names.add(name)
            slots.add(slot)

    # ------------------------------------------------------------------
    # 对外入口
    # ------------------------------------------------------------------
    def run(self) -> VersionChainResult:
        if self.resume_from:
            return self._run_resume()
        return self._run_fresh()

    # ------------------------------------------------------------------
    # 新建版本链
    # ------------------------------------------------------------------
    def _run_fresh(self) -> VersionChainResult:
        if self.layout.manifest_path.exists():
            raise OutputExistsError(
                "输出目录已存在 manifest.json；请更换输出目录或使用 resume_from 续跑"
            )
        self.layout.ensure_dirs()

        now = self._clock()
        v0_path = self.layout.version_path("v0")
        baseline_result: Optional[BaselineResult] = None
        if self.baseline_builder is not None:
            try:
                baseline_result = self.baseline_builder(
                    source=self.source,
                    output_path=v0_path,
                    layout=self.layout,
                    check_report=self.initial_report,
                    config=self.config,
                    now=now,
                )
            except FileParserError:
                raise
            except Exception as exc:
                raise FileParserError(
                    f"v0 基线生成失败: {type(exc).__name__}: {exc}"
                ) from exc
            if not isinstance(baseline_result, BaselineResult):
                raise FileParserError(
                    "v0 基线生成器必须返回 BaselineResult"
                )
            if not v0_path.is_file():
                raise FileParserError("v0 基线生成器未产出 v0 文档")
        else:
            shutil.copyfile(self.source, v0_path)
        v0_sha = _sha256_file(v0_path)

        manifest = ManifestStore.create(
            self.layout,
            source_path=self.source,
            source_sha256=self._source_sha256,
            config_snapshot=_config_snapshot(self.config),
            initial_report=self.initial_report,
            created_at=now,
        )
        if baseline_result is not None:
            manifest.data["baseline"] = dict(baseline_result.details or {})
            if baseline_result.notes:
                manifest.data["baseline_notes"] = list(
                    baseline_result.notes
                )

        probe_ok = True
        skip_reason = ""
        if self.codec is not None:
            probe_target = (
                v0_path if baseline_result is not None else self.source
            )
            try:
                self.codec.probe(probe_target)
            except Exception as exc:
                probe_ok = False
                skip_reason = str(exc) or type(exc).__name__

        can_process = probe_ok
        if (
            can_process
            and baseline_result is None
            and self.initial_report.status != "issues"
        ):
            can_process = False
            skip_reason = (
                f"检测状态为 {self.initial_report.status}，无需处理"
            )
        manifest.set_preflight(ok=can_process, reason=skip_reason)

        inventory: List[ElementRecord] = []
        seq = 0
        if self.codec is not None and probe_ok:
            try:
                raw = self.codec.scan_elements(v0_path)
                inventory, seq = assign_baseline_ids(raw)
            except Exception as exc:
                manifest.data.setdefault("preflight", {})[
                    "inventory_error"
                ] = f"{type(exc).__name__}: {exc}"
                inventory, seq = [], 0
        manifest.set_inventory("v0", inventory)
        manifest.set_element_seq(seq)

        v0_details: Dict[str, Any] = {
            "source": dict(manifest.data["source"]),
            "initial_check": self.initial_report.to_dict(),
        }
        if baseline_result is not None:
            v0_details["baseline"] = dict(baseline_result.details or {})
            v0_details["baseline_notes"] = list(baseline_result.notes)
        v0_record = VersionRecord(
            version_id="v0",
            parent=None,
            pass_name="",
            path=self.layout.relpath(v0_path),
            sha256=v0_sha,
            created_at=now,
            element_count=len(inventory),
            details=v0_details,
        )
        manifest.add_version(v0_record)
        manifest.set_current("v0", v0_record.path)
        manifest.save(now=now)

        return self._execute_passes(
            manifest,
            self.passes,
            overall_initial=self.initial_report,
            current_record=v0_record,
            current_report=self.initial_report,
            current_inventory=inventory,
            current_seq=seq,
            can_process=can_process,
            preflight_reason=skip_reason,
            versions=[v0_record],
            recheck_reports={},
        )

    # ------------------------------------------------------------------
    # 断点续跑 / 从中间版本继续
    # ------------------------------------------------------------------
    def _run_resume(self) -> VersionChainResult:
        manifest = ManifestStore.load(self.layout)
        stored_sha = (manifest.data.get("source") or {}).get("sha256", "")
        if stored_sha and stored_sha != self._source_sha256:
            raise FileParserError(
                "当前源文件与已有 manifest 记录的 sha256 不一致，无法续跑"
            )
        resume_id = str(self.resume_from or "")
        versions = manifest.versions
        record = next(
            (item for item in versions if item.version_id == resume_id),
            None,
        )
        if record is None:
            raise FileParserError(f"manifest 中不存在版本 {resume_id}")
        version_path = self.layout.resolve_relative(record.path)
        if not version_path.is_file():
            raise FileParserError(f"版本文件不存在: {version_path}")

        if resume_id == "v0":
            start_index = 0
            raw_initial = manifest.data.get("initial_check")
            overall_initial = (
                CheckReport.from_dict(raw_initial)
                if isinstance(raw_initial, dict)
                else self.initial_report
            )
            current_report = overall_initial
        else:
            start_index = -1
            for index, pass_obj in enumerate(self.passes):
                if getattr(pass_obj, "name", "") == record.pass_name:
                    start_index = index + 1
                    break
            if start_index < 0:
                raise FileParserError(
                    f"无法续跑：当前处理趟列表中没有产出 {resume_id} 的趟 "
                    f"{record.pass_name!r}"
                )
            raw_initial = manifest.data.get("initial_check")
            overall_initial = (
                CheckReport.from_dict(raw_initial)
                if isinstance(raw_initial, dict)
                else self.initial_report
            )
            current_report = manifest.read_recheck(resume_id)
            if current_report is None:
                try:
                    current_report = self.rechecker.recheck(version_path)
                except Exception as exc:
                    raise FileParserError(
                        f"续跑复查 {resume_id} 失败: {exc}"
                    ) from exc
                manifest.write_recheck(resume_id, current_report)

        inventory = manifest.get_inventory(resume_id)
        if not inventory and self.codec is not None:
            try:
                raw = self.codec.scan_elements(version_path)
                inventory, seq = assign_baseline_ids(raw)
                manifest.set_inventory(resume_id, inventory)
                manifest.set_element_seq(seq)
            except Exception as exc:
                LOGGER.debug("续跑扫描元素清单失败: %s", exc)
                inventory = []
        preflight = manifest.data.get("preflight") or {}
        can_process = bool(preflight.get("ok", True))
        preflight_reason = str(preflight.get("reason") or "")
        if (
            can_process
            and self.baseline_builder is None
            and current_report.status != "issues"
        ):
            can_process = False
            preflight_reason = (
                f"检测状态为 {current_report.status}，无需处理"
            )

        return self._execute_passes(
            manifest,
            self.passes[start_index:],
            overall_initial=overall_initial,
            current_record=record,
            current_report=current_report,
            current_inventory=inventory,
            current_seq=manifest.element_seq(),
            can_process=can_process,
            preflight_reason=preflight_reason,
            versions=versions,
            recheck_reports={},
        )

    # ------------------------------------------------------------------
    # 逐趟执行
    # ------------------------------------------------------------------
    def _allocate_version_id(
        self, base_slot: str, versions: List[VersionRecord]
    ) -> str:
        used = {item.version_id for item in versions}
        if (
            base_slot not in used
            and not self.layout.version_path(base_slot).exists()
        ):
            return base_slot
        index = 2
        while True:
            candidate = f"{base_slot}-r{index}"
            if (
                candidate not in used
                and not self.layout.version_path(candidate).exists()
            ):
                return candidate
            index += 1

    def _map_word_issue_pages(
        self, report: CheckReport, version_path: Path
    ) -> None:
        try:
            from .pdf.locator_mapping import map_word_locators_to_pdf_pages

            map_word_locators_to_pdf_pages(
                report, version_path, self.layout.work_dir
            )
        except Exception as exc:
            LOGGER.debug("PDF 复查定位映射跳过: %s", exc)

    def _execute_passes(
        self,
        manifest: ManifestStore,
        passes_to_run: Sequence[Any],
        *,
        overall_initial: CheckReport,
        current_record: VersionRecord,
        current_report: CheckReport,
        current_inventory: List[ElementRecord],
        current_seq: int,
        can_process: bool,
        preflight_reason: str,
        versions: List[VersionRecord],
        recheck_reports: Dict[str, CheckReport],
    ) -> VersionChainResult:
        current_path = self.layout.resolve_relative(current_record.path)
        baseline_report = overall_initial

        for pass_obj in passes_to_run:
            pass_name = str(getattr(pass_obj, "name", ""))
            base_slot = str(getattr(pass_obj, "version_id", ""))
            started_at = self._clock()

            if not can_process:
                reason = preflight_reason or "文件无需处理"
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=base_slot,
                    parent_version=current_record.version_id,
                    status="skipped",
                    reason=reason,
                    started_at=started_at,
                    finished_at=self._clock(),
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue

            if self.source.suffix.lower() == ".pdf":
                self._map_word_issue_pages(current_report, current_path)
            issues = current_report.issue_set
            try:
                enabled = bool(pass_obj.enabled(issues, self.config))
            except Exception as exc:
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=base_slot,
                    parent_version=current_record.version_id,
                    status="failed",
                    reason=f"判定启趟失败: {type(exc).__name__}: {exc}",
                    started_at=started_at,
                    finished_at=self._clock(),
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue

            if not enabled:
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=base_slot,
                    parent_version=current_record.version_id,
                    status="skipped",
                    reason="能力位未启用或当前版本无对应问题",
                    started_at=started_at,
                    finished_at=self._clock(),
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue

            actual_vid = self._allocate_version_id(base_slot, versions)
            candidate_path = (
                self.layout.versions_dir / f".{actual_vid}.candidate.docx"
            )
            if candidate_path.exists():
                try:
                    candidate_path.unlink()
                except OSError:
                    pass

            ctx = PassContext(
                source_docx=self.source,
                input_version_id=current_record.version_id,
                input_docx=current_path,
                output_docx=candidate_path,
                work_dir=self.layout.work_dir,
                layout=self.layout,
                check_report=current_report,
                issues=issues,
                elements=list(current_inventory),
                config=self.config,
                model_client=self.model_client,
                renderer=self.renderer,
                baseline=dict(manifest.data.get("baseline") or {}),
            )

            try:
                result = pass_obj.run(ctx)
            except Exception as exc:
                LOGGER.debug("处理趟 %s 失败", pass_name, exc_info=True)
                self._cleanup_candidate(candidate_path)
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=actual_vid,
                    parent_version=current_record.version_id,
                    status="failed",
                    reason=f"{type(exc).__name__}: {exc}",
                    started_at=started_at,
                    finished_at=self._clock(),
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue

            if result is None:
                result = PassResult()
            if not isinstance(result, PassResult):
                self._cleanup_candidate(candidate_path)
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=actual_vid,
                    parent_version=current_record.version_id,
                    status="failed",
                    reason=(
                        "处理趟返回类型非法: "
                        f"{type(result).__name__}，应为 PassResult"
                    ),
                    started_at=started_at,
                    finished_at=self._clock(),
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue
            result_dict = result.to_dict()

            if not result.changed:
                self._cleanup_candidate(candidate_path)
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=actual_vid,
                    parent_version=current_record.version_id,
                    status="no_change",
                    reason="处理趟未产生变更",
                    started_at=started_at,
                    finished_at=self._clock(),
                    result=result_dict,
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue

            if not candidate_path.is_file():
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=actual_vid,
                    parent_version=current_record.version_id,
                    status="failed",
                    reason="处理趟声明有变更但未生成输出文件",
                    started_at=started_at,
                    finished_at=self._clock(),
                    result=result_dict,
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue

            if self.codec is not None:
                try:
                    self.codec.validate(candidate_path)
                except Exception as exc:
                    self._cleanup_candidate(candidate_path)
                    outcome = self._make_outcome(
                        pass_name=pass_name,
                        version_id=actual_vid,
                        parent_version=current_record.version_id,
                        status="failed",
                        reason=f"输出校验失败: {type(exc).__name__}: {exc}",
                        started_at=started_at,
                        finished_at=self._clock(),
                        result=result_dict,
                    )
                    self._register_outcome(manifest, outcome)
                    manifest.save(now=outcome["finished_at"])
                    continue

            out_sha = _sha256_file(candidate_path)
            if out_sha == current_record.sha256:
                self._cleanup_candidate(candidate_path)
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=actual_vid,
                    parent_version=current_record.version_id,
                    status="no_change",
                    reason="输出与输入字节一致",
                    started_at=started_at,
                    finished_at=self._clock(),
                    result=result_dict,
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue

            after_report: Optional[CheckReport] = None
            gate: Optional[QualityGateResult] = None
            if self.recheck_enabled:
                try:
                    after_report = self.rechecker.recheck(candidate_path)
                except Exception as exc:
                    self._cleanup_candidate(candidate_path)
                    outcome = self._make_outcome(
                        pass_name=pass_name,
                        version_id=actual_vid,
                        parent_version=current_record.version_id,
                        status="failed",
                        reason=f"复查失败: {type(exc).__name__}: {exc}",
                        started_at=started_at,
                        finished_at=self._clock(),
                        result=result_dict,
                    )
                    self._register_outcome(manifest, outcome)
                    manifest.save(now=outcome["finished_at"])
                    continue
                try:
                    gate = pass_obj.quality_gate(
                        current_report, after_report, result, self.config,
                        baseline=baseline_report,
                    )
                    if gate is None:
                        gate = QualityGateResult(accepted=True)
                except Exception as exc:
                    gate = QualityGateResult(
                        accepted=False,
                        reasons=[f"质量门异常: {type(exc).__name__}: {exc}"],
                    )
                if not gate.accepted:
                    self._cleanup_candidate(candidate_path)
                    rejected_path = manifest.write_recheck(
                        actual_vid, after_report, rejected=True
                    )
                    reason = "；".join(gate.reasons) or "质量门未通过"
                    outcome = self._make_outcome(
                        pass_name=pass_name,
                        version_id=actual_vid,
                        parent_version=current_record.version_id,
                        status="vetoed",
                        reason=reason,
                        started_at=started_at,
                        finished_at=self._clock(),
                        result=result_dict,
                        quality_gate=gate.to_dict(),
                        recheck={
                            "path": self.layout.relpath(rejected_path),
                            "status": after_report.status,
                            "problem_stats": problem_stats(after_report),
                        },
                    )
                    self._register_outcome(manifest, outcome)
                    manifest.save(now=outcome["finished_at"])
                    continue

            new_inventory: List[ElementRecord] = []
            new_seq = current_seq
            if self.codec is not None:
                try:
                    raw_records = self.codec.scan_elements(candidate_path)
                    new_inventory, new_seq = inherit_element_ids(
                        raw_records,
                        current_inventory,
                        new_origin=pass_name,
                    )
                except Exception as exc:
                    self._cleanup_candidate(candidate_path)
                    outcome = self._make_outcome(
                        pass_name=pass_name,
                        version_id=actual_vid,
                        parent_version=current_record.version_id,
                        status="failed",
                        reason=(
                            "元素清单扫描失败: "
                            f"{type(exc).__name__}: {exc}"
                        ),
                        started_at=started_at,
                        finished_at=self._clock(),
                        result=result_dict,
                    )
                    self._register_outcome(manifest, outcome)
                    manifest.save(now=outcome["finished_at"])
                    continue

            final_path = self.layout.version_path(actual_vid)
            if final_path.exists():
                self._cleanup_candidate(candidate_path)
                outcome = self._make_outcome(
                    pass_name=pass_name,
                    version_id=actual_vid,
                    parent_version=current_record.version_id,
                    status="failed",
                    reason=f"目标版本文件已存在: {final_path.name}",
                    started_at=started_at,
                    finished_at=self._clock(),
                    result=result_dict,
                )
                self._register_outcome(manifest, outcome)
                manifest.save(now=outcome["finished_at"])
                continue
            os.replace(candidate_path, final_path)
            finished_at = self._clock()

            recheck_info: Dict[str, Any] = {}
            recheck_rel = ""
            if after_report is not None:
                recheck_path = manifest.write_recheck(
                    actual_vid, after_report
                )
                recheck_rel = self.layout.relpath(recheck_path)
                recheck_reports[actual_vid] = after_report
                recheck_info = {
                    "path": recheck_rel,
                    "status": after_report.status,
                    "problem_stats": problem_stats(after_report),
                }

            details: Dict[str, Any] = {
                "pass_name": pass_name,
                "pass_version_slot": base_slot,
                "consumed_issues": list(result.issues_consumed),
                "mutations": [item.to_dict() for item in result.mutations],
                "skipped": [item.to_dict() for item in result.skipped],
                "unresolved": [item.to_dict() for item in result.unresolved],
                "model_calls": result.model_calls.to_dict(),
                "issues_before": problem_stats(current_report),
                "issues_after": (
                    problem_stats(after_report)
                    if after_report is not None
                    else None
                ),
                "recheck_report": recheck_rel,
                "quality_gate": gate.to_dict() if gate is not None else None,
                "notes": list(result.notes),
                "extra": dict(result.extra or {}),
                "config_snapshot": _config_snapshot(self.config),
            }
            new_record = VersionRecord(
                version_id=actual_vid,
                parent=current_record.version_id,
                pass_name=pass_name,
                path=self.layout.relpath(final_path),
                sha256=out_sha,
                created_at=finished_at,
                element_count=len(new_inventory),
                details=details,
            )
            manifest.add_version(new_record)
            manifest.set_inventory(actual_vid, new_inventory)
            manifest.set_element_seq(new_seq)
            manifest.set_current(actual_vid, new_record.path)

            outcome = self._make_outcome(
                pass_name=pass_name,
                version_id=actual_vid,
                parent_version=current_record.version_id,
                status="accepted",
                reason="",
                started_at=started_at,
                finished_at=finished_at,
                result=result_dict,
                quality_gate=gate.to_dict() if gate is not None else None,
                recheck=recheck_info,
                output_sha256=out_sha,
            )
            self._register_outcome(manifest, outcome)
            manifest.save(now=finished_at)

            current_record = new_record
            current_path = final_path
            if after_report is not None:
                current_report = after_report
            current_inventory = new_inventory
            current_seq = new_seq
            versions.append(new_record)

        finished_at = self._clock()
        for record in versions:
            if record.version_id in recheck_reports:
                continue
            existing = manifest.read_recheck(record.version_id)
            if existing is not None:
                recheck_reports[record.version_id] = existing

        report = build_report(
            source=self.source,
            initial_report=overall_initial,
            final_report=current_report,
            manifest_data=manifest.data,
            generated_at=finished_at,
        )
        manifest.data["final_version"] = current_record.version_id
        manifest.data["final_docx"] = current_record.path
        manifest.data["current_version"] = current_record.version_id
        manifest.data["stats"] = report["problem_stats"]
        manifest.data["final_report"] = "report.json"
        write_json_atomic(self.layout.report_path, report)
        manifest.save(now=finished_at)

        final_docx = self.layout.resolve_relative(current_record.path)
        return VersionChainResult(
            final_docx=final_docx,
            final_version=current_record.version_id,
            versions=list(versions),
            manifest=manifest.data,
            manifest_path=self.layout.manifest_path,
            recheck_reports=recheck_reports,
            skipped_reasons=list(report.get("skipped_reasons") or []),
            stats=report.get("problem_stats") or {},
            report=report,
            work_dir=self.layout.work_dir,
        )

    # ------------------------------------------------------------------
    # 内部工具
    # ------------------------------------------------------------------
    @staticmethod
    def _cleanup_candidate(path: Path) -> None:
        try:
            if path.exists():
                path.unlink()
        except OSError:
            pass

    @staticmethod
    def _make_outcome(
        *,
        pass_name: str,
        version_id: str,
        parent_version: str,
        status: str,
        reason: str,
        started_at: str,
        finished_at: str,
        result: Optional[Dict[str, Any]] = None,
        quality_gate: Optional[Dict[str, Any]] = None,
        recheck: Optional[Dict[str, Any]] = None,
        output_sha256: str = "",
    ) -> Dict[str, Any]:
        return {
            "pass": pass_name,
            "version_id": version_id,
            "parent_version": parent_version,
            "status": status,
            "reason": reason,
            "started_at": started_at,
            "finished_at": finished_at,
            "result": result,
            "quality_gate": quality_gate,
            "recheck": recheck,
            "output_sha256": output_sha256,
        }

    def _register_outcome(
        self, manifest: ManifestStore, outcome: Dict[str, Any]
    ) -> None:
        manifest.add_outcome(outcome)
        pass_name = outcome.get("pass", "")
        version_id = outcome.get("version_id", "")
        status = outcome.get("status", "")
        reason = outcome.get("reason", "")
        if status != "accepted" and reason:
            manifest.add_skipped(
                reason,
                pass_name=pass_name,
                version_id=version_id,
                stage=status,
            )
        result = outcome.get("result") or {}
        for key in ("skipped", "unresolved"):
            for item in result.get(key) or []:
                item_reason = str(item.get("reason") or "")
                if not item_reason:
                    continue
                manifest.add_skipped(
                    item_reason,
                    pass_name=pass_name,
                    version_id=version_id,
                    stage=key,
                    category=str(item.get("category") or ""),
                    location=str(item.get("location") or ""),
                    element_id=str(item.get("element_id") or ""),
                )
