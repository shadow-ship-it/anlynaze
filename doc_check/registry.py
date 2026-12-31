# -*- coding: utf-8 -*-
"""问题类别注册表：category -> role / 位 / 覆盖范围 / 处理动作 / owner。"""

from dataclasses import dataclass
from typing import Dict, List, Optional

from .constants import ROLE_INFO, ROLE_PROBLEM, ROLE_ROUTE

_VALID_ROLES = {ROLE_PROBLEM, ROLE_ROUTE, ROLE_INFO}
_VALID_BITS = {"", "H", "I", "T"}


@dataclass(frozen=True)
class CategorySpec:
    category: str
    role: str
    bit: str
    scope: str
    action: str
    owner: str
    handled_by: str = ""
    no_process_reason: str = ""


CATEGORY_REGISTRY: Dict[str, CategorySpec] = {
    "heading_as_body": CategorySpec(
        category="heading_as_body",
        role=ROLE_PROBLEM,
        bit="H",
        scope="Word/PDF 正文样式的疑似标题段落；不含目录条目、表内文字、页眉页脚",
        action="v3 标题趟（DOCX / PDF）",
        owner="file_parser/docx/heading_pass.py；file_parser/pdf/heading_pass.py",
        handled_by="v3",
    ),
    "word_images": CategorySpec(
        category="word_images",
        role=ROLE_PROBLEM,
        bit="I",
        scope="Word 正文流图片：正文段落与表格/嵌套单元格内图片，整页扫描图单独标记",
        action="v2 图片趟",
        owner="file_parser/docx/image_pass.py",
        handled_by="v2",
    ),
    "nested_table": CategorySpec(
        category="nested_table",
        role=ROLE_PROBLEM,
        bit="T",
        scope="DOCX 顶层表中任意深度的嵌套表；PDF 为 pdf_facts 嵌套对（bbox 包含启发式）",
        action="v1 表格趟（DOCX 嵌套表兄弟表导出；PDF 嵌套表模型重建）",
        owner="file_parser/docx/table_pass.py；file_parser/pdf/table_pass.py",
        handled_by="v1",
    ),
    "cross_page_table": CategorySpec(
        category="cross_page_table",
        role=ROLE_PROBLEM,
        bit="T",
        scope="DOCX 跨页且表头未设置重复标题行的表格；PDF 为 pdf_facts 贴底+顶部续表对",
        action="v1 表格趟（DOCX tblHeader 重复标题行；PDF 跨页表合并重建）",
        owner="file_parser/docx/table_pass.py；file_parser/pdf/table_pass.py",
        handled_by="v1",
    ),
    "table_exists": CategorySpec(
        category="table_exists",
        role=ROLE_PROBLEM,
        bit="T",
        scope="DOCX 顶层表格（存在即标记，与嵌套/跨页检测独立，默认关闭）",
        action="v1 表格趟（仅 table_format=html_text 时整表转 HTML 文本段落）",
        owner="file_parser/docx/table_pass.py；file_parser/docx/table_formats.py",
        handled_by="v1",
    ),
    "unruled_table": CategorySpec(
        category="unruled_table",
        role=ROLE_PROBLEM,
        bit="T",
        scope="PDF 无完整框线的 text 策略表格及疑似未检出表格区域（pdf_facts）",
        action="v1 表格趟（PDF 模型表格重建）",
        owner="file_parser/pdf/table_pass.py",
        handled_by="v1",
    ),
    "toc": CategorySpec(
        category="toc",
        role=ROLE_INFO,
        bit="H",
        scope="目录区域、条目与正文目标定位（辅助标题趟，不单独作为问题项）",
        action="v3 标题趟（目录优先，不单独处理）",
        owner="file_parser/docx/toc.py；heading_pass.py",
        handled_by="v3",
    ),
    "scanned_pdf": CategorySpec(
        category="scanned_pdf",
        role=ROLE_ROUTE,
        bit="",
        scope="PDF 扫描件文档级路由标记（与 pdf_facts 同源），不是 DOCX 处理项",
        action="PDF 基线路由 / 提示（整页视觉）",
        owner="file_parser/pdf/facts.py；workflow PDF 分支",
    ),
    "landscape_pdf": CategorySpec(
        category="landscape_pdf",
        role=ROLE_ROUTE,
        bit="",
        scope="PDF 横版页面文档级路由标记（与 pdf_facts 同源），不是 DOCX 处理项",
        action="PDF 基线路由 / 提示（横版坐标提示）",
        owner="file_parser/pdf/facts.py；workflow PDF 分支",
    ),
    "pdf_images": CategorySpec(
        category="pdf_images",
        role=ROLE_PROBLEM,
        bit="I",
        scope="PDF 页内图片候选（pdf_facts.image_candidates，含矢量聚类，已过滤装饰图）",
        action="v2 图片趟（PDF 图片）",
        owner="file_parser/pdf/image_pass.py",
        handled_by="v2",
    ),
    "merged_cells": CategorySpec(
        category="merged_cells",
        role=ROLE_PROBLEM,
        bit="",
        scope="Excel 合并单元格（现有 Excel 链路）",
        action="现有 Excel 链路（doc2llm 清理）",
        owner="doc2llm/excel_clean.py",
        handled_by="legacy-excel",
    ),
    "header_not_first_row": CategorySpec(
        category="header_not_first_row",
        role=ROLE_PROBLEM,
        bit="",
        scope="Excel 表头不在首行（现有 Excel 链路）",
        action="现有 Excel 链路（仅提示，不自动迁移）",
        owner="workflow Excel 分支",
        no_process_reason="现有链路不自动迁移表头位置，仅保留检测提示",
    ),
    "ppt_file": CategorySpec(
        category="ppt_file",
        role=ROLE_PROBLEM,
        bit="",
        scope="PowerPoint 文件占位标记（现有 PPT 链路）",
        action="现有 PPT 链路（doc2pdf/doc2llm）",
        owner="workflow PPT 分支",
        handled_by="legacy-ppt",
    ),
    "image_file": CategorySpec(
        category="image_file",
        role=ROLE_PROBLEM,
        bit="",
        scope="图片文件占位标记（现有图片链路）",
        action="现有图片链路（doc2llm）",
        owner="workflow 图片分支",
        handled_by="legacy-image",
    ),
}

REGISTRY = CATEGORY_REGISTRY


def get_category(category: str) -> Optional[CategorySpec]:
    return CATEGORY_REGISTRY.get(category)


def get_issue_role(category: str, default: str = ROLE_PROBLEM) -> str:
    spec = get_category(category)
    return spec.role if spec is not None else default


def get_issue_action(category: str, default: str = "") -> str:
    spec = get_category(category)
    return spec.action if spec is not None else default


def registered_categories() -> List[str]:
    return sorted(CATEGORY_REGISTRY)


def validate_registry(
    specs: Optional[Dict[str, CategorySpec]] = None,
) -> List[str]:
    errors: List[str] = []
    items = CATEGORY_REGISTRY if specs is None else specs
    for key, spec in items.items():
        if key != spec.category:
            errors.append(
                "%s: 键名与 category 不一致（%s）" % (key, spec.category)
            )
        if spec.role not in _VALID_ROLES:
            errors.append(
                "%s: role 非法（%s）" % (spec.category, spec.role)
            )
        if spec.bit not in _VALID_BITS:
            errors.append("%s: 位非法（%s）" % (spec.category, spec.bit))
        for field_name in ("scope", "action", "owner"):
            if not str(getattr(spec, field_name) or "").strip():
                errors.append(
                    "%s: 缺少 %s" % (spec.category, field_name)
                )
        if spec.role == ROLE_PROBLEM and not (
            spec.handled_by.strip() or spec.no_process_reason.strip()
        ):
            errors.append(
                "%s: problem 类别缺少处理趟或显式不处理原因"
                % spec.category
            )
    return errors


def assert_registry_valid() -> None:
    errors = validate_registry()
    if errors:
        raise ValueError("问题类别注册表不完整：\n" + "\n".join(errors))
