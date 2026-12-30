"""Entry point for WatersMassQuant modern WebView2 desktop application."""
from __future__ import annotations

import ctypes
import os
import sys
import traceback


def _resource_path(rel_path: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel_path)


def _enable_high_dpi() -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(1)
            except Exception:
                pass


def _show_error_box(title: str, msg: str) -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.user32.MessageBoxW(0, msg, title, 0x10)
            return
        except Exception:
            pass
    print(f"{title}: {msg}", file=sys.stderr)


def main() -> None:
    _enable_high_dpi()
    try:
        import webview
        from gui.bridge import QuantApi

        api = QuantApi()
        html_path = _resource_path(os.path.join("gui", "web", "index.html"))
        ico_path = _resource_path(os.path.join("assets", "app.ico"))

        window = webview.create_window(
            title="Waters MassLynx 批量积分工作站 (WatersMassQuant)",
            url=html_path,
            js_api=api,
            width=1420,
            height=880,
            min_size=(1100, 680),
            background_color="#F1F5F9",
        )
        api.attach_window(window)

        start_kwargs = {"gui": "edgechromium", "debug": False}
        if os.path.exists(ico_path):
            start_kwargs["icon"] = ico_path
        webview.start(**start_kwargs)
    except Exception:
        _show_error_box("WatersMassQuant 启动异常", traceback.format_exc())
        sys.exit(1)


if __name__ == "__main__":
    main()
