from __future__ import annotations


class FileParserError(Exception):
    """file_parser 公共基座异常基类。"""


class InvalidPackageError(FileParserError):
    """不是有效的 OOXML zip 包或缺少必要部件。"""


class EncryptedPackageError(FileParserError):
    """文档已加密，无法安全重写。"""


class SignedPackageError(FileParserError):
    """文档带数字签名，任何修改都会使签名失效。"""


class XmlValidationError(FileParserError):
    """XML 部件解析校验失败。"""


class ConfigError(FileParserError):
    """配置读取或校验失败。"""


class OutputExistsError(FileParserError):
    """输出目录已存在 manifest，且未要求续跑。"""
