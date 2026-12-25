from __future__ import annotations

import copy
import time
from typing import Any, Dict, List, Optional

from lxml import etree

from ..errors import EncryptedPackageError, SignedPackageError
from ..models import (
    CheckReport,
    IssueSet,
    Mutation,
    PassResult,
    QualityGateResult,
    SkippedItem,
)
from ..ooxml import OoxmlPackage
from ..passes import BasePass, PassContext
from ..report import problem_stats
from ..xmlutil import W_NS, serialize_xml, w
from .heading_llm import HeadingLLMClassifier
from .heading_rule import analyze_heading_rules
from .heading_response import _parse_llm_response, _profile_signature
from .heading_targets import (
    _TargetError,
    _resolve_paragraph,
    _set_paragraph_heading,
    _user_element_id,
    skip_target as _skip_target,
)
from .heading_toc import validate_toc_entries
from .toc import StyleCatalog, heading_profile, scan_heading_structure

__all__ = ["HeadingPass", "_parse_llm_response"]

_HEADING_CATEGORY = "heading_as_body"
_STYLES_PART = "word/styles.xml"
_STYLES_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "wordprocessingml.styles+xml"
)
_STYLES_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
)


class HeadingPass(BasePass):
    """v3 标题趟：目录定级 + 文本模型判定 + 样式回写。"""

    name = "heading"
    version_id = "v3"

    def enabled(self, issues: IssueSet, config: Any) -> bool:
        if not bool(getattr(config, "enable_headings", False)):
            return False
        if any(item.is_problem() and item.category == _HEADING_CATEGORY
               for item in issues):
            return True
        if not bool(getattr(config, "enable_toc_heading_levels", False)):
            return False
        return any(
            item.category == "toc" and isinstance(item.locator, dict)
            and item.locator.get("kind") == "toc"
            and bool(item.locator.get("entries"))
            for item in issues
        )

    def run(self, ctx: PassContext) -> PassResult:
        result = PassResult()
        started = time.perf_counter()
        config = ctx.config
        issues = [
            item for item in ctx.issues
            if item.is_problem() and item.category == _HEADING_CATEGORY
        ]
        toc_issue = next(
            (item for item in ctx.issues
             if item.category == "toc" and isinstance(item.locator, dict)
             and item.locator.get("kind") == "toc"),
            None,
        )
        toc_enabled = bool(getattr(config, "enable_toc_heading_levels", False))
        toc_entries_present = bool(
            toc_issue is not None and (toc_issue.locator or {}).get("entries"))
        if not issues and not (toc_enabled and toc_entries_present):
            return result
        if not bool(getattr(config, "enable_headings", False)):
            for issue in issues:
                result.skipped.append(SkippedItem(
                    reason="标题处理总开关未启用（enable_headings=false）",
                    category=issue.category, location=issue.location,
                ))
            return result

        try:
            package = OoxmlPackage(
                ctx.input_docx,
                allow_signed=bool(getattr(config, "allow_signed_docx", False)),
            )
        except (SignedPackageError, EncryptedPackageError) as exc:
            reason = str(exc) or type(exc).__name__
            for issue in issues:
                result.skipped.append(SkippedItem(
                    reason=f"受保护文档跳过标题处理：{reason}",
                    category=issue.category, location=issue.location,
                ))
            result.notes.append(f"跳过标题处理：{reason}")
            return result

        root = package.parse_part("word/document.xml")
        body = root.find(w("body"))
        if body is None:
            result.notes.append("word/document.xml 缺少 w:body，跳过标题处理")
            return result
        styles_existing = package.has(_STYLES_PART)
        if styles_existing:
            styles_root = package.parse_part(_STYLES_PART)
        else:
            styles_root = etree.Element(w("styles"), nsmap={"w": W_NS})
            normal = etree.SubElement(styles_root, w("style"))
            normal.set(w("type"), "paragraph")
            normal.set(w("default"), "1")
            normal.set(w("styleId"), "Normal")
            normal_name = etree.SubElement(normal, w("name"))
            normal_name.set(w("val"), "Normal")
        structure = scan_heading_structure(body, styles_root)
        catalog = structure.catalog
        assert catalog is not None

        toc_region: set = set()
        if toc_issue is not None:
            raw_region = toc_issue.locator.get("region_paragraphs") or []
            for value in raw_region:
                if isinstance(value, bool):
                    continue
                try:
                    toc_region.add(int(value))
                except (TypeError, ValueError):
                    continue
        strict_toc = bool(toc_enabled and toc_entries_present)
        has_toc = bool(
            toc_entries_present
            or (structure.toc_kind != "none" and structure.toc_entries)
        )
        rule_mode = bool(
            getattr(config, "enable_heading_rule_inference", False)
        ) and not has_toc
        numbering_root = None
        if rule_mode and package.has("word/numbering.xml"):
            numbering_root = package.parse_part("word/numbering.xml")
        rule_analysis = (
            analyze_heading_rules(
                structure, numbering_root=numbering_root
            )
            if rule_mode else None
        )
        toc_levels: Dict[int, int] = {}
        invalid_toc_targets: set = set()
        if toc_enabled and toc_issue is not None:
            toc_levels, invalid_toc_targets = validate_toc_entries(
                toc_issue, structure, toc_region, config, result
            )

        records: List[Dict[str, Any]] = []
        targets: List[Dict[str, Any]] = []
        used_indices: set = set()

        for issue_index, issue in enumerate(issues):
            locator = issue.locator if isinstance(issue.locator, dict) else {}
            base_record: Dict[str, Any] = {
                "paragraph": None, "text": "",
                "source": str(locator.get("source") or ""),
                "locator": copy.deepcopy(locator),
                "toc_level": locator.get("toc_level"), "llm_level": None,
                "level": None, "style_before": "", "style_after": "",
                "matched_by": "", "cache_hit": False,
                "disposition": "unprocessed", "status": "", "reason": "",
            }
            try:
                paragraph = _resolve_paragraph(structure, locator)
            except _TargetError as exc:
                reason = f"无法定位标题候选段: {exc.reason}"
                base_record.update(status=exc.kind, reason=reason)
                records.append(base_record)
                item = SkippedItem(
                    reason=reason, category=issue.category,
                    location=issue.location,
                    detail={"locator": copy.deepcopy(locator)},
                )
                if exc.kind == "in_table":
                    result.skipped.append(item)
                else:
                    result.unresolved.append(item)
                continue
            base_record.update({
                "paragraph": paragraph.index,
                "text": paragraph.visible_text,
                "style_before": paragraph.style_id,
                "style_name": paragraph.style_name,
            })
            blocked = next(
                ((status, reason)
                 for condition, status, reason in (
                     (paragraph.index in used_indices, "duplicate",
                      "同一段落被重复报告，已跳过"),
                     (paragraph.generated, "generated",
                      "前序趟生成的摘要/表格段落不作为标题处理"),
                     (paragraph.index in toc_region, "toc_region",
                      "目录区域段落不作为标题处理"),
                 ) if condition),
                None,
            )
            if blocked:
                status, reason = blocked
                base_record.update(status=status, reason=reason)
                records.append(base_record)
                result.skipped.append(SkippedItem(
                    reason=reason, category=issue.category,
                    location=issue.location,
                    detail={"paragraph": paragraph.index},
                ))
                continue
            used_indices.add(paragraph.index)
            records.append(base_record)
            targets.append({
                "issue_index": issue_index, "issue": issue,
                "paragraph": paragraph, "record": base_record,
            })
            if toc_enabled and not toc_issue:
                raw_toc_level = locator.get("toc_level")
                try:
                    locator_level = (
                        int(raw_toc_level)
                        if raw_toc_level not in (None, "") else None)
                except (TypeError, ValueError):
                    locator_level = None
                if (locator_level is not None and 1 <= locator_level <= 9
                        and str(locator.get("source") or "") == "toc_target"):
                    toc_levels[paragraph.index] = locator_level

        profile = heading_profile(structure)
        profile_sig = _profile_signature(profile)

        llm_targets: List[Dict[str, Any]] = []
        not_in_toc_count = 0
        if rule_mode and rule_analysis is not None:
            for target in targets:
                paragraph = target["paragraph"]
                record = target["record"]
                decision = rule_analysis.decisions.get(paragraph.index)
                if decision is not None:
                    record.update({
                        "rule_score": round(decision.score, 4),
                        "rule_raw": decision.raw,
                        "rule_family": decision.family,
                        "rule_reasons": list(decision.reasons),
                        "num_label": decision.num_label,
                        "raw_llm_level": None,
                        "level_source": (
                            "rule" if decision.is_heading else ""
                        ),
                    })
                if (
                    decision is None
                    or not decision.is_heading
                    or decision.level is None
                ):
                    _skip_target(
                        target, result, status="rule_non_heading",
                        reason="纯规则模式未判定为高置信标题，保持原文不处理",
                    )
                    continue
                if (
                    paragraph.style_kind == "heading"
                    and paragraph.heading_level == decision.level
                ):
                    _skip_target(
                        target, result, status="already_rule_level",
                        reason="段落已是指定层级标题，无需改写",
                    )
                    continue
                record["level"] = int(decision.level)
                self._apply_heading(
                    ctx, target, int(decision.level), from_toc=False,
                    profile=profile, catalog=catalog, result=result,
                    matched_by="rule",
                )
        else:
            for target in targets:
                paragraph = target["paragraph"]
                record = target["record"]
                source = str(record.get("source") or "")
                toc_level = toc_levels.get(paragraph.index)
                is_toc_target = (
                    source == "toc_target" and toc_level is not None
                )
                if is_toc_target and (strict_toc or toc_enabled):
                    record["matched_by"] = "toc"
                    record["level"] = toc_level
                    self._apply_heading(
                        ctx, target, int(toc_level), from_toc=True,
                        profile=profile, catalog=catalog, result=result,
                    )
                    continue
                if strict_toc:
                    if paragraph.index in invalid_toc_targets:
                        _skip_target(
                            target, result, status="toc_entry_unresolved",
                            reason="目录条目无效，无法按目录定级，保持正文")
                    else:
                        _skip_target(
                            target, result, status="not_in_toc",
                            reason="目录外候选不提升为标题，保留正文（有目录严格按目录）")
                        not_in_toc_count += 1
                    continue
                llm_targets.append(target)

        if not rule_mode and llm_targets:
            HeadingLLMClassifier(
                ctx,
                llm_targets,
                profile=profile,
                profile_sig=profile_sig,
                toc_levels=toc_levels,
                result=result,
            ).run()
            pending_apply = [
                target
                for target in llm_targets
                if target["record"]["disposition"] == "unprocessed"
                and target["record"].get("llm_level") is not None
            ]
            if not strict_toc and not profile and pending_apply:
                stack: List[int] = []
                for target in sorted(
                    pending_apply, key=lambda item: item["paragraph"].index
                ):
                    record = target["record"]
                    raw_level = int(record["llm_level"])
                    while stack and raw_level < stack[-1]:
                        stack.pop()
                    if not stack or raw_level > stack[-1]:
                        stack.append(raw_level)
                    record["raw_llm_level"] = raw_level
                    record["level"] = len(stack)
                    record["level_normalized"] = True
            for target in pending_apply:
                record = target["record"]
                llm_level = record.get("level")
                if llm_level is None:
                    llm_level = record.get("llm_level")
                if llm_level is None:
                    continue
                self._apply_heading(
                    ctx, target, int(llm_level), from_toc=False,
                    profile=profile, catalog=catalog, result=result,
                )

        if result.changed:
            package.set_xml_part("word/document.xml", root)
            if catalog.dirty:
                if not styles_existing:
                    package.put_part(_STYLES_PART, serialize_xml(styles_root))
                    package.ensure_content_type_override(
                        _STYLES_PART, _STYLES_CONTENT_TYPE)
                    rels = package.iter_relationships("word/document.xml")
                    if not any(
                        str(rel.get("type") or "").rstrip("/").endswith("/styles")
                        for rel in rels
                    ):
                        package.add_relationship(
                            "word/document.xml", _STYLES_REL_TYPE, "styles.xml")
                else:
                    package.set_xml_part(_STYLES_PART, styles_root)
            package.save(ctx.output_docx)

        result.extra["headings"] = records
        result.extra["styles_modified"] = sorted(
            set(result.extra.get("styles_modified") or []))
        if toc_issue is not None:
            invalid_count = sum(
                1 for item in result.unresolved if item.category == "toc")
            result.extra["toc"] = {
                "toc_kind": toc_issue.locator.get("toc_kind", ""),
                "entry_count": len(toc_issue.locator.get("entries") or []),
                "graded": len(toc_levels),
                "mode": "strict" if strict_toc else "",
                "invalid_entry_count": invalid_count,
                "not_in_toc": not_in_toc_count,
            }
        result.extra["toc_mode"] = "strict" if strict_toc else ""
        if rule_mode and rule_analysis is not None:
            result.extra["heading_rule_mode"] = True
            result.extra["heading_rule"] = rule_analysis.summary_dict()
        result.model_calls.duration_seconds = round(
            time.perf_counter() - started, 4)
        return result

    def quality_gate(
        self, before: CheckReport, after: CheckReport,
        result: PassResult, config: Any,
        baseline: Optional[CheckReport] = None,
    ) -> QualityGateResult:
        reasons: List[str] = []
        before_counts = problem_stats(before)["occurrences"]
        after_counts = problem_stats(after)["occurrences"]
        toc_mode = str((result.extra or {}).get("toc_mode") or "") == "strict"
        if toc_mode:
            before_heading = self._toc_target_problem_count(before)
            after_heading = self._toc_target_problem_count(after)
            baseline_heading = (
                self._toc_target_problem_count(baseline)
                if baseline is not None else before_heading
            )
        else:
            before_heading = int(before_counts.get(_HEADING_CATEGORY, 0))
            after_heading = int(after_counts.get(_HEADING_CATEGORY, 0))
            baseline_heading = (
                int(problem_stats(baseline)["occurrences"].get(
                    _HEADING_CATEGORY, 0))
                if baseline is not None else before_heading
            )
        inherited = max(0, before_heading - baseline_heading)
        label = "目录目标 heading_as_body" if toc_mode else "heading_as_body"
        if toc_mode and before_heading == 0:
            if after_heading > 0:
                reasons.append(
                    "复查新增目录目标 heading_as_body 问题"
                    f"（0 -> {after_heading}）"
                )
        elif after_heading >= before_heading:
            if inherited > 0:
                if after_heading > before_heading:
                    reasons.append(
                        f"复查新增 {label} 问题"
                        f"（{before_heading} -> {after_heading}）"
                    )
            else:
                reasons.append(
                    f"{label} 数量未减少"
                    f"（{before_heading} -> {after_heading}）"
                )
        for category in sorted(set(before_counts) | set(after_counts)):
            if category == _HEADING_CATEGORY:
                continue
            if int(after_counts.get(category, 0)) > int(
                before_counts.get(category, 0)
            ):
                reasons.append(f"复查新增问题类别 {category}")
        return QualityGateResult(accepted=not reasons, reasons=reasons)

    def _apply_heading(
        self, ctx: PassContext, target: Dict[str, Any], level: int, *,
        from_toc: bool, profile: Dict[int, Dict[str, Any]],
        catalog: StyleCatalog, result: PassResult,
        matched_by: Optional[str] = None,
    ) -> None:
        config = ctx.config
        paragraph = target["paragraph"]
        record = target["record"]
        issue = target["issue"]
        style_id: Optional[str] = None
        style_modified_id: Optional[str] = None

        if level in profile:
            info = catalog.get(str(profile[level].get("style_id") or ""))
            if info is not None:
                style_id = info.style_id
        if style_id is None:
            spec = config.style_spec(level)
            info = catalog.find_exact(spec.style_id, spec.name)
            if info is not None:
                style_id = info.style_id
            else:
                style_id = catalog.create_style(spec, level).style_id
                record["style_created"] = style_id
                style_modified_id = style_id
        if style_modified_id:
            modified = list(result.extra.get("styles_modified") or [])
            if style_modified_id not in modified:
                modified.append(style_modified_id)
            result.extra["styles_modified"] = modified
        if style_id is None:
            _skip_target(
                target, result, status="no_heading_style",
                reason=f"文档无实际使用的 {level} 级标题样式，保持正文")
            return
        style_before = paragraph.style_id
        level_before = paragraph.heading_level
        _set_paragraph_heading(
            paragraph.element, style_id, level,
            clear_direct_formatting=bool(
                getattr(config, "clear_direct_formatting", True)),
        )
        paragraph.style_id = style_id
        paragraph.heading_level = level
        paragraph.style_kind = "heading"
        effective_matched_by = (
            matched_by or ("toc" if from_toc else "llm")
        )
        record.update({
            "disposition": "processed", "status": "ok", "reason": "",
            "level": level, "style_after": style_id,
            "matched_by": effective_matched_by,
        })
        result.changed = True
        result.issues_consumed.append(copy.deepcopy(issue.to_dict()))
        result.mutations.append(
            Mutation(
                element_id=_user_element_id(paragraph),
                action="set_heading_style",
                location=issue.location,
                category=_HEADING_CATEGORY,
                before={"paragraph": paragraph.index,
                        "style_id": style_before, "level": level_before},
                after={"paragraph": paragraph.index,
                       "style_id": style_id, "level": level},
                provenance={"source": "heading_pass", "version": "v3",
                            "matched_by": effective_matched_by,
                            "text": paragraph.visible_text[:80]},
            )
        )

    def _toc_target_problem_count(self, report: CheckReport) -> int:
        return sum(
            1 for item in report.issues
            if item.is_problem() and item.category == _HEADING_CATEGORY
            and isinstance(item.locator, dict)
            and str(item.locator.get("source") or "") == "toc_target"
        )
