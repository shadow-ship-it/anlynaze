from __future__ import annotations

from typing import Set, Tuple

from lxml import etree

from ..xmlutil import w


def bookmark_state(root: etree._Element) -> Tuple[int, Set[str]]:
    max_id = -1
    names: Set[str] = set()
    for tag in ("bookmarkStart", "bookmarkEnd"):
        for node in root.iter(w(tag)):
            raw_id = node.get(w("id"))
            try:
                if raw_id is not None:
                    max_id = max(max_id, int(str(raw_id).strip()))
            except (TypeError, ValueError):
                pass
            if tag == "bookmarkStart":
                name = node.get(w("name"))
                if name:
                    names.add(name)
    return max_id, names


class BookmarkAllocator:
    """为生成段落分配唯一书签 ID 与名称。"""

    def __init__(self, root: etree._Element) -> None:
        max_id, names = bookmark_state(root)
        self.next_id = max_id + 1
        self.names = names

    def allocate(self, base: str) -> Tuple[int, str]:
        name = base
        suffix = 2
        while name in self.names:
            name = f"{base}_{suffix}"
            suffix += 1
        bookmark_id = self.next_id
        self.next_id += 1
        self.names.add(name)
        return bookmark_id, name
