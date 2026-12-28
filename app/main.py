"""格式转换（B2+）入口。用项目 venv 的 pythonw.exe 启动，无控制台窗口。

    <项目>\\.venv\\Scripts\\pythonw.exe <项目>\\app\\main.py
"""
import os
import sys
import traceback
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

ROOT = APP_DIR.parent


def _enable_dpi():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def main():
    _enable_dpi()
    from core import logging_setup
    lg = logging_setup.setup()
    try:
        from ui.main_window import MainWindow
        app = MainWindow()
        app.mainloop()
    except Exception:
        lg.error("启动失败：\n" + traceback.format_exc())
        try:
            from tkinter import messagebox
            messagebox.showerror("格式转换", "启动失败：\n" + traceback.format_exc())
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
