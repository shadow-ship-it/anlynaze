from __future__ import annotations

from pathlib import Path
from typing import Iterable, Optional, Union

from .models import DocxTocFixConfig, TocAndSplitResult
from .splitter import split_docx_by_levels
from .toc_fix import fix_headings_by_toc


def fix_toc_and_split(
    source: Path,
    levels: Union[str, int, Iterable[int]],
    *,
    output_docx: Optional[Path] = None,
    split_output_dir: Optional[Path] = None,
    config: Optional[DocxTocFixConfig] = None,
    include_front_matter: bool = True,
    overwrite: bool = True,
    carry_parent_headings: bool = True,
) -> TocAndSplitResult:
    fix_result = fix_headings_by_toc(
        source, output=output_docx, config=config
    )
    split_outputs = split_docx_by_levels(
        fix_result.output,
        levels,
        split_output_dir,
        include_front_matter=include_front_matter,
        overwrite=overwrite,
        carry_parent_headings=carry_parent_headings,
    )
    return TocAndSplitResult(fix=fix_result, split_outputs=split_outputs)
