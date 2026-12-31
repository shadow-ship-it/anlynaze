# -*- coding: utf-8 -*-
"""doc2pdf - 面向多模态模型的文档预处理流水线。

包结构：
    constants       常量与格式白名单
    errors          异常类型
    context         运行配置
    utils           通用工具
    com             Office COM 会话
    engines/        各转换引擎（Office / LibreOffice / 图像）
    archives        ZIP 解压与 PDF 合并
    crypto          .enc 解密（默认不启用）
    converter       archive 模式的统一转换调度
    pipeline        LLM 流水线
    cli             命令行入口
"""

from .constants import APP_NAME

__version__ = "1.3.0"

__all__ = ["APP_NAME", "__version__"]
