from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, Set, Union

from ..models import CheckReport, Issue, IssueSet

CAPABILITY_HEADING = "H"
CAPABILITY_IMAGE = "I"
CAPABILITY_TABLE = "T"

CAPABILITY_CATEGORIES = {
    CAPABILITY_TABLE: frozenset(
        {"nested_table", "cross_page_table", "table_exists"}
    ),
    CAPABILITY_IMAGE: frozenset({"word_images"}),
    CAPABILITY_HEADING: frozenset({"heading_as_body"}),
}


@dataclass(frozen=True)
class CapabilitySet:
    tables: bool = False
    images: bool = False
    headings: bool = False

    def bits(self) -> Set[str]:
        flags = (
            (CAPABILITY_TABLE, self.tables),
            (CAPABILITY_IMAGE, self.images),
            (CAPABILITY_HEADING, self.headings),
        )
        return {bit for bit, enabled in flags if enabled}


def _issues_of(
    source: Union[CheckReport, IssueSet, Iterable[Issue]]
) -> Iterable[Issue]:
    return getattr(source, "issues", source)


def derive_capabilities(
    source: Union[CheckReport, IssueSet, Iterable[Issue]]
) -> CapabilitySet:
    categories = {
        item.category for item in _issues_of(source) if item.is_problem()
    }
    return CapabilitySet(
        tables=bool(categories & CAPABILITY_CATEGORIES[CAPABILITY_TABLE]),
        images=bool(categories & CAPABILITY_CATEGORIES[CAPABILITY_IMAGE]),
        headings=bool(categories & CAPABILITY_CATEGORIES[CAPABILITY_HEADING]),
    )


def has_capability(
    source: Union[CheckReport, IssueSet, Iterable[Issue]], bit: str
) -> bool:
    wanted = CAPABILITY_CATEGORIES.get(bit, frozenset())
    return any(
        item.is_problem() and item.category in wanted
        for item in _issues_of(source)
    )
