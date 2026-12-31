# -*- coding: utf-8 -*-
"""`.enc` 解密能力。

默认 `--enc-mode copy` 不启用本模块；保留这些实现是为了在明确需要时
通过 `--enc-mode decrypt` 恢复原有的“嗅探 + 多算法尝试 + 外部命令”能力。
"""

import base64
import hashlib
import shlex
import subprocess
from pathlib import Path
from typing import List, Optional, Tuple

from .context import Context
from .errors import ConversionError, DependencyError
from .logging_setup import LOG
from .utils import detect_ooxml, looks_like_text, quote_cmd_arg, sniff_kind


def evp_bytes_to_key(password: bytes, salt: bytes, key_len: int,
                     iv_len: int, digest: str) -> Tuple[bytes, bytes]:
    """OpenSSL EVP_BytesToKey 兼容实现。"""
    data = b""
    previous = b""
    while len(data) < key_len + iv_len:
        previous = hashlib.new(digest, previous + password + salt).digest()
        data += previous
    return data[:key_len], data[key_len:key_len + iv_len]


def aes_cbc_decrypt(key: bytes, iv: bytes, ciphertext: bytes) -> Optional[bytes]:
    try:
        from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
    except ImportError as exc:
        raise DependencyError(
            "无法解密 .enc：请安装 cryptography（pip install cryptography）"
        ) from exc
    if not ciphertext or len(ciphertext) % 16:
        return None
    try:
        decryptor = Cipher(algorithms.AES(key), modes.CBC(iv)).decryptor()
        plain = decryptor.update(ciphertext) + decryptor.finalize()
    except Exception:
        return None
    if not plain:
        return None
    padding = plain[-1]
    if padding < 1 or padding > 16 or plain[-padding:] != bytes([padding]) * padding:
        return None
    return plain[:-padding]


def plausible_document(data: Optional[bytes]) -> bool:
    if not data:
        return False
    return sniff_kind(data[:16]) is not None or looks_like_text(data)


def decrypt_with_password(raw: bytes, password: str) -> Optional[bytes]:
    if not password:
        return None
    password_bytes = password.encode("utf-8")
    candidates: List[Tuple[str, Optional[bytes]]] = []

    # 1) openssl enc（带 Salted__ 头）
    if raw.startswith(b"Salted__") and len(raw) > 32:
        salt, ciphertext = raw[8:16], raw[16:]
        for digest in ("md5", "sha256"):
            key, iv = evp_bytes_to_key(password_bytes, salt, 32, 16, digest)
            candidates.append(("openssl-aes-256-cbc-" + digest,
                               aes_cbc_decrypt(key, iv, ciphertext)))
        try:
            material = hashlib.pbkdf2_hmac("sha256", password_bytes, salt, 10000, 48)
            candidates.append(("openssl-pbkdf2-sha256",
                               aes_cbc_decrypt(material[:32], material[32:], ciphertext)))
        except Exception:
            pass

    # 2) 常见裸 AES-CBC：密钥 = SHA256(口令)，IV 前置或全零
    if len(raw) > 32 and len(raw) % 16 == 0:
        key = hashlib.sha256(password_bytes).digest()
        candidates.append(("aes-256-cbc-iv-prefix",
                           aes_cbc_decrypt(key, raw[:16], raw[16:])))
        candidates.append(("aes-256-cbc-zero-iv",
                           aes_cbc_decrypt(key, b"\x00" * 16, raw)))
        direct_key = (password_bytes + b"\x00" * 32)[:32]
        candidates.append(("aes-256-cbc-direct-key",
                           aes_cbc_decrypt(direct_key, b"\x00" * 16, raw)))

    # 3) Fernet
    if raw.startswith(b"gAAAAA"):
        try:
            from cryptography.fernet import Fernet
            if len(password_bytes) == 44:
                fernet_key = password_bytes
            else:
                fernet_key = base64.urlsafe_b64encode(
                    hashlib.sha256(password_bytes).digest()
                )
            candidates.append(("fernet", Fernet(fernet_key).decrypt(raw)))
        except Exception:
            pass

    for name, plain in candidates:
        if plausible_document(plain):
            LOG.info("解密成功，算法: %s", name)
            return plain
    return None


def _split_command(command: str) -> List[str]:
    """把受信任的命令模板拆成参数列表，不交给 shell 解释。

    占位符由 :func:`quote_cmd_arg` 加引号，这里去掉成对外层引号；未加引号的
    Windows 路径反斜杠会原样保留，避免文件名中的 ``&``、``|`` 等被 cmd.exe
    当成命令分隔符执行。
    """
    argv: List[str] = []
    for token in shlex.split(command, posix=False):
        if len(token) >= 2 and token[0] == token[-1] and token[0] in "\"'":
            token = token[1:-1]
        argv.append(token)
    return argv


def decrypt_with_command(src: Path, dst: Path, ctx: Context) -> Optional[bytes]:
    if not ctx.decrypt_cmd:
        return None
    command = ctx.decrypt_cmd.format(
        input=quote_cmd_arg(str(src)),
        output=quote_cmd_arg(str(dst)),
        password=quote_cmd_arg(ctx.password or ""),
    )
    LOG.info("调用外部解密命令: %s", command)
    try:
        completed = subprocess.run(_split_command(command), shell=False,
                                   timeout=ctx.timeout,
                                   stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    except subprocess.TimeoutExpired as exc:
        raise ConversionError("外部解密命令超时") from exc
    if completed.returncode != 0 or not dst.exists():
        message = (completed.stderr or completed.stdout or b"").decode("utf-8", "replace")
        raise ConversionError("外部解密命令执行失败: %s" % message.strip()[:500])
    data = dst.read_bytes()
    if not data:
        raise ConversionError("外部解密命令未产生有效数据")
    return data


def decrypt_enc(src: Path, ctx: Context, work: Path) -> Tuple[bytes, str]:
    """解密 `.enc` 并识别真实类型，返回 (字节, 扩展名)。

    只负责“拿到明文 + 判断类型”，不负责后续转换，避免与调度模块循环依赖。
    """
    raw = src.read_bytes()
    kind = sniff_kind(raw[:16])
    if kind:
        LOG.info(".enc 文件未加密，真实类型: %s", kind)
        return raw, kind
    if looks_like_text(raw):
        LOG.info(".enc 文件实际为纯文本")
        return raw, ".txt"

    plain = None
    if ctx.decrypt_cmd:
        plain = decrypt_with_command(src, work / "decrypted.bin", ctx)
    if plain is None:
        plain = decrypt_with_password(raw, ctx.password or "")
    if plain is None:
        if not ctx.password:
            raise ConversionError(
                ".enc 需要密码，请使用 --password 或环境变量 DOC2PDF_PASSWORD；"
                "也可通过 --decrypt-cmd 接入自有解密程序"
            )
        raise ConversionError(
            ".enc 解密失败：密码错误或算法不受支持；"
            "其他算法请使用 --decrypt-cmd"
        )

    kind = sniff_kind(plain[:16])
    if kind is None and looks_like_text(plain):
        kind = ".txt"
    if kind is None:
        raise ConversionError("解密结果类型无法识别，无法进入流水线")
    if kind == ".zip":
        ooxml = detect_ooxml(plain)
        if ooxml:
            LOG.info("解密结果为 OOXML 文档: %s", ooxml)
            kind = ooxml
    return plain, kind
