# -*- coding: utf-8 -*-
"""Remove characters that are illegal in XML 1.0 before handing text to lxml.

Model responses and PyMuPDF text spans can contain control characters such as
``\\x00``, ``\\x0b`` or ``\\x0c``.  lxml refuses to serialise them and raises::

    ValueError: All strings must be XML compatible: Unicode or ASCII,
    no NULL bytes or control characters

Sanitising both Word output text and table HTML attributes keeps those paths
from aborting a document.
"""

from __future__ import annotations

import re

# XML 1.0 valid characters: #x9, #xA, #xD, #x20-#xD7FF, #xE000-#xFFFD,
# #x10000-#x10FFFF.  Vertical tab / form feed usually represent a visual
# line break in PDF text, so map them to a space; delete the rest.
_XML_INVALID_RE = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]"
)


def _replace_invalid(match: re.Match) -> str:
    return " " if match.group() in "\x0b\x0c" else ""


def sanitize_xml_text(value: str) -> str:
    if not isinstance(value, str) or not value:
        return value
    # 单次扫描比连续三次正则替换快约 3 倍。
    return _XML_INVALID_RE.sub(_replace_invalid, value)
