# -*- coding: utf-8 -*-
"""检测项配置：控制各检测器是否执行。"""

from dataclasses import dataclass


@dataclass
class Checks:
    """各检测项开关，默认全部开启（table_exists 默认关闭）。

    标题、图片为独立开关；表格拆成“嵌套”和“跨页”两类，
    由 `tables` 总开关与各自子开关共同决定。
    `table_exists` 为可选的“存在表格即标记”检测项，需显式开启。
    另含 PDF 扫描件/横版、Excel 表头/合并单元格、PPT 文件标记等开关。
    """

    headings: bool = True
    images: bool = True
    tables: bool = True
    table_nested: bool = True
    table_cross_page: bool = True
    table_unruled: bool = True
    table_exists: bool = False
    heading_rule_inference: bool = False
    real_format_detection: bool = False
    scanned: bool = True
    landscape: bool = True
    excel_header: bool = True
    excel_merged: bool = True
    ppt: bool = True

    def nested_enabled(self) -> bool:
        return self.tables and self.table_nested

    def cross_page_enabled(self) -> bool:
        return self.tables and self.table_cross_page

    def unruled_enabled(self) -> bool:
        return self.tables and self.table_unruled

    def exists_enabled(self) -> bool:
        return self.tables and self.table_exists
