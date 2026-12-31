# -*- coding: utf-8 -*-
"""异常类型。"""


class ConversionError(RuntimeError):
    """可预期的转换失败。"""


class DependencyError(ConversionError):
    """缺少依赖或外部程序。"""
