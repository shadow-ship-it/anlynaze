# -*- coding: utf-8 -*-
"""Fallback for environments where the native ``jiter`` extension is blocked.

The OpenAI SDK imports ``jiter`` only for incremental parsing of streaming
chat completions.  On locked-down Windows hosts an application control policy
can reject ``jiter.pyd`` with ``DLL load failed while importing jiter`` even
though the rest of the SDK is pure Python.

doc2llm uses non-streaming requests, so a standard-library ``json.loads``
implementation is sufficient.  The stub is registered in ``sys.modules``
before ``openai`` imports the streaming module, which keeps the SDK importable
without loading the blocked native binary.
"""

from __future__ import annotations

import importlib
import json
import sys
import types
from typing import Any, Optional

_STUB_INSTALLED = False


def _from_json_stub(
    data: Any,
    /,
    *,
    partial_mode: bool = False,
    **kwargs: Any,
) -> Optional[Any]:
    """Parse complete JSON; ``partial_mode`` is accepted for API compatibility."""
    if isinstance(data, (bytes, bytearray, memoryview)):
        data = bytes(data).decode("utf-8")
    return json.loads(data)


def install_stub() -> types.ModuleType:
    global _STUB_INSTALLED
    module = types.ModuleType("jiter")
    module.__doc__ = "Pure-Python fallback for the optional jiter extension"
    module.from_json = _from_json_stub
    sys.modules["jiter"] = module
    _STUB_INSTALLED = True
    return module


def ensure_jiter_available() -> bool:
    """Import native ``jiter`` when possible, otherwise install the stub.

    Returns True when the native extension is usable and False when the
    pure-Python fallback was installed.
    """
    if "jiter" in sys.modules:
        return not _STUB_INSTALLED
    try:
        importlib.import_module("jiter")
    except ImportError:
        install_stub()
        return False
    return True
