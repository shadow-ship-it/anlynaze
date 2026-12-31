from __future__ import annotations

import multiprocessing
import sys
from typing import List, Optional

from doc2llm import cli
from doc2llm.preflight import main as preflight_main
from doc2llm.split import main as split_main

_SUBCOMMANDS = {
    "preflight": preflight_main,
    "split": split_main,
}


def main(argv: Optional[List[str]] = None) -> int:
    multiprocessing.freeze_support()
    args = list(sys.argv[1:] if argv is None else argv)
    if args and args[0] == "excel":
        from doc2llm.excel_clean import main as excel_main

        return excel_main(args[1:])
    if args and args[0] in _SUBCOMMANDS:
        return _SUBCOMMANDS[args[0]](args[1:])
    return cli.main(args)


if __name__ == "__main__":
    sys.exit(main())