# -*- coding: utf-8 -*-
"""Office COM 会话管理。"""

import os
from typing import Dict, Optional

from .constants import (
    MSO_AUTOMATION_SECURITY_FORCE_DISABLE,
    PP_ALERTS_NONE,
    PPT_PROG_IDS,
    WORD_PROG_IDS,
    WPS_PPT_PROG_IDS,
    WPS_WORD_PROG_IDS,
)
from .errors import ConversionError, DependencyError
from .logging_setup import LOG


class ComSession:
    """复用 Word / PowerPoint / WPS 进程，失败后自动回收。"""

    def __init__(self) -> None:
        self._apps: Dict[str, object] = {}

    def get(self, kind: str) -> object:
        if kind in self._apps:
            app = self._apps[kind]
            # Office 在隐藏模式下关闭最后一个文档后可能自行退出，先探活再复用
            try:
                _ = app.Version
                return app
            except Exception:
                LOG.warning("COM 进程已失效，重新启动: %s", kind)
                self.reset(kind)
        if os.name != "nt":
            raise DependencyError("COM 转换仅支持 Windows")
        try:
            import win32com.client
        except ImportError as exc:
            raise DependencyError("缺少 pywin32，请执行: pip install pywin32") from exc

        prog_ids = {
            "word": WORD_PROG_IDS,
            "ppt": PPT_PROG_IDS,
            "wps_word": WPS_WORD_PROG_IDS,
            "wps_ppt": WPS_PPT_PROG_IDS,
        }[kind]

        last_error: Optional[Exception] = None
        for prog_id in prog_ids:
            app = None
            try:
                app = win32com.client.DispatchEx(prog_id)
                self._configure(kind, app)
                self._apps[kind] = app
                LOG.debug("已启动 COM 服务: %s", prog_id)
                return app
            except Exception as exc:  # noqa: BLE001
                last_error = exc
                if app is not None:
                    try:
                        app.Quit()
                    except Exception:
                        pass
        raise ConversionError(
            "无法启动 COM 组件 %s: %s" % ("/".join(prog_ids), last_error)
        )

    @staticmethod
    def _configure(kind: str, app: object) -> None:
        try:
            app.Visible = False
        except Exception:
            pass
        if kind in ("word", "wps_word"):
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            try:
                app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                pass
            # 不自动刷新文档中的外部链接/OLE 数据，减少打开文档时的外部访问。
            try:
                app.Options.UpdateLinksAtOpen = False
            except Exception:
                pass
        elif kind in ("ppt", "wps_ppt"):
            try:
                app.DisplayAlerts = PP_ALERTS_NONE
            except Exception:
                pass
            try:
                app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                pass

    def reset(self, kind: str) -> None:
        app = self._apps.pop(kind, None)
        if app is None:
            return
        try:
            app.Quit()
        except Exception:
            pass

    def close(self) -> None:
        for kind in list(self._apps):
            self.reset(kind)
