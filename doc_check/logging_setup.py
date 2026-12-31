# -*- coding: utf-8 -*-
"""日志配置。"""

import logging

from .constants import APP_NAME

LOG = logging.getLogger(APP_NAME)


def setup_logging(verbose: bool) -> None:
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )
    logging.getLogger("pdfminer").setLevel(logging.WARNING)
    logging.getLogger("docx").setLevel(logging.WARNING)
