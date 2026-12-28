"""PDF 完整工具页对话框（tkinter / ttk，本地离线）。

功能：压缩、旋转、加水印、加密、解密、页面提取、页面重排。

线程约定：
- Tk 控件只在主线程创建和更新；
- 「开始」后后台线程只调用 :mod:`core.pdf_tools` 并把结果放入 ``queue.Queue``；
- 主线程通过 ``after`` 轮询队列，结果回来后恢复按钮并弹中文提示。

``log_cb`` 可为 ``log_cb(文本)`` 或 ``log_cb(级别, 文本)``；写日志失败不会影响处理。
"""
from __future__ import annotations

import math
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable

from core import pdf_tools

_OPS: tuple[tuple[str, str], ...] = (
    ("压缩 PDF", "compress"),
    ("旋转", "rotate"),
    ("添加水印", "watermark"),
    ("加密", "encrypt"),
    ("解密", "decrypt"),
    ("提取页面", "extract"),
    ("重排页面", "reorder"),
)
_OP_KEY_BY_DISPLAY = {display: key for display, key in _OPS}
_OP_NAMES = {
    "compress": "压缩",
    "rotate": "旋转",
    "watermark": "加水印",
    "encrypt": "加密",
    "decrypt": "解密",
    "extract": "提取页面",
    "reorder": "重排页面",
}
_OUTPUT_SUFFIX = {
    "compress": "_compress",
    "rotate": "_rotate",
    "watermark": "_watermark",
    "encrypt": "_encrypt",
    "decrypt": "_decrypt",
    "extract": "_extract",
    "reorder": "_reorder",
}


class _InputError(Exception):
    """界面输入校验失败（转为中文提示，不进入后台线程）。"""


class _StartCancelled(Exception):
    """用户取消覆盖已有输出文件。"""


def _human_size(num: float | int) -> str:
    try:
        size = float(num)
    except (TypeError, ValueError):
        return "—"
    if size < 0 or not math.isfinite(size):
        return "—"
    units = ("B", "KB", "MB", "GB", "TB")
    idx = 0
    while size >= 1024 and idx < len(units) - 1:
        size /= 1024.0
        idx += 1
    if idx == 0:
        return f"{int(size)} B"
    return f"{size:.1f} {units[idx]}"


def _same_file(a: Path, b: Path) -> bool:
    try:
        if a.exists() and b.exists() and os.path.samefile(a, b):
            return True
    except OSError:
        pass
    try:
        return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))
    except OSError:
        return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def _trim_path(value: str) -> str:
    return str(value or "").strip().strip('"')


class PdfToolsDialog(tk.Toplevel):
    """PDF 完整工具页（非模态；父窗口可见时 transient 于父窗口）。"""

    POLL_MS = 120
    WINDOW_WIDTH = 720
    WINDOW_HEIGHT = 560
    MIN_WIDTH = 660
    MIN_HEIGHT = 500

    def __init__(self, master, log_cb: Callable[..., Any] | None = None, default_dir: str = ""):
        super().__init__(master)
        self._parent = master
        self._log_cb = log_cb
        self._default_dir = _trim_path(default_dir)

        self._closed = False
        self._running = False
        self._worker_thread: threading.Thread | None = None
        self._poll_after_id: str | None = None
        self._result_q: "queue.Queue[tuple[str, str, Any]]" = queue.Queue()

        self._param_frames: dict[str, ttk.Frame] = {}
        self._current_op = ""
        self._current_dst: Path | None = None
        self._current_params: dict[str, Any] = {}
        self._current_page_count = 0
        self._last_output = ""
        self._last_auto_output = ""
        self._fit_width = self.WINDOW_WIDTH
        self._fit_height = self.WINDOW_HEIGHT

        self.title("PDF 工具")
        try:
            # 父窗口隐藏（如无头测试）时不要设为 transient，否则子窗口也会被隐藏。
            if master is not None and int(master.winfo_viewable()):
                self.transient(master)
        except tk.TclError:
            pass
        self.geometry(f"{self.WINDOW_WIDTH}x{self.WINDOW_HEIGHT}")
        self.minsize(self.MIN_WIDTH, self.MIN_HEIGHT)

        # ---------- 变量 ----------
        self.input_var = tk.StringVar(master=self, value="")
        self.output_var = tk.StringVar(master=self, value="")
        self.op_var = tk.StringVar(master=self, value=_OPS[0][0])
        self.info_var = tk.StringVar(master=self, value="请选择要处理的 PDF 文件。")
        self.status_var = tk.StringVar(master=self, value="就绪：选择 PDF 与操作后点击「开始」。")

        self.compress_dpi_var = tk.StringVar(master=self, value="120")
        self.compress_quality_var = tk.StringVar(master=self, value="60")
        self.rotate_angle_var = tk.StringVar(master=self, value="90")
        self.watermark_text_var = tk.StringVar(master=self, value="内部资料")
        self.opacity_var = tk.DoubleVar(master=self, value=0.25)
        self.opacity_text_var = tk.StringVar(master=self, value="0.25")
        self.fontsize_var = tk.StringVar(master=self, value="48")
        self.diagonal_var = tk.BooleanVar(master=self, value=True)
        self.encrypt_password_var = tk.StringVar(master=self, value="")
        self.encrypt_confirm_var = tk.StringVar(master=self, value="")
        self.decrypt_password_var = tk.StringVar(master=self, value="")
        self.extract_spec_var = tk.StringVar(master=self, value="1-2")
        self.reorder_spec_var = tk.StringVar(master=self, value="2,1,3")

        # ---------- 界面 ----------
        self._build()
        # 所有参数 Frame 此时都叠在同一格内，req 尺寸取各操作最大值；据此让
        # 高 DPI 字体放大后窗口仍能完整容纳控件，再切换到初始操作。
        self.update_idletasks()
        self._fit_width = max(self.WINDOW_WIDTH, int(self.winfo_reqwidth()))
        self._fit_height = max(self.WINDOW_HEIGHT, int(self.winfo_reqheight()))
        self._set_running_ui(False)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind("<Escape>", lambda _e: self._on_close())
        self._on_operation_changed(force_output=False)
        self.update_idletasks()
        self._center_on_parent()
        try:
            self.lift()
            self.focus_set()
        except tk.TclError:
            pass

    # ==================================================================
    # 界面构建
    # ==================================================================
    def _build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        outer = ttk.Frame(self, padding=12)
        outer.grid(row=0, column=0, sticky="nsew")
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        # ---------- 文件与操作 ----------
        top = ttk.LabelFrame(outer, text="PDF 文件与操作", padding=(10, 6))
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(1, weight=1)

        ttk.Label(top, text="PDF 文件：").grid(row=0, column=0, sticky="w", pady=3)
        # 宽度在 grid 中拉伸；较小的字符宽度可避免 150% DPI 时把窗口首选宽度撑大。
        self.input_entry = ttk.Entry(top, textvariable=self.input_var, width=36)
        self.input_entry.grid(row=0, column=1, sticky="ew", padx=(4, 6), pady=3)
        ttk.Button(top, text="浏览…", width=8, command=self._browse_input).grid(
            row=0, column=2, sticky="e", pady=3
        )
        ttk.Label(
            top,
            textvariable=self.info_var,
            foreground="#6B7280",
            anchor="w",
        ).grid(row=1, column=1, columnspan=2, sticky="ew", padx=(4, 0))

        ttk.Label(top, text="操作：").grid(row=2, column=0, sticky="w", pady=(6, 2))
        self.op_combo = ttk.Combobox(
            top,
            textvariable=self.op_var,
            values=[display for display, _key in _OPS],
            state="readonly",
            width=22,
        )
        self.op_combo.grid(row=2, column=1, sticky="w", padx=(4, 6), pady=(6, 2))
        self.op_combo.bind("<<ComboboxSelected>>", self._on_operation_selected)
        self.input_entry.bind("<FocusOut>", self._on_input_focus_out)
        self.input_entry.bind("<Return>", self._on_input_return)

        # ---------- 参数（随操作切换显示） ----------
        params = ttk.LabelFrame(outer, text="参数", padding=(10, 6))
        params.grid(row=1, column=0, sticky="nsew", pady=(10, 0))
        params.columnconfigure(0, weight=1)
        params.rowconfigure(0, weight=1)
        host = ttk.Frame(params)
        host.grid(row=0, column=0, sticky="nsew")
        host.columnconfigure(0, weight=1)
        host.rowconfigure(0, weight=1)
        self._param_host = host
        self._build_param_frames(host)

        # ---------- 输出文件 ----------
        out = ttk.LabelFrame(outer, text="输出文件", padding=(10, 6))
        out.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        out.columnconfigure(1, weight=1)
        ttk.Label(out, text="保存为：").grid(row=0, column=0, sticky="w", pady=3)
        self.output_entry = ttk.Entry(out, textvariable=self.output_var, width=36)
        self.output_entry.grid(row=0, column=1, sticky="ew", padx=(4, 6), pady=3)
        ttk.Button(out, text="浏览…", width=8, command=self._browse_output).grid(
            row=0, column=2, sticky="e", pady=3
        )
        self.output_entry.bind("<KeyRelease>", self._on_output_edited)

        ttk.Label(
            outer,
            text="全程本地处理、不联网；不会覆盖源 PDF。输出先写同目录临时文件，校验成功后再替换。",
            foreground="#6B7280",
            wraplength=680,
            justify="left",
        ).grid(row=3, column=0, sticky="w", pady=(8, 0))

        # ---------- 进度 / 状态 / 按钮 ----------
        self.progress = ttk.Progressbar(outer, mode="indeterminate")
        self.progress.grid(row=4, column=0, sticky="ew", pady=(8, 0))

        self.status_label = ttk.Label(
            outer,
            textvariable=self.status_var,
            foreground="#374151",
            anchor="w",
            justify="left",
            wraplength=680,
        )
        self.status_label.grid(row=5, column=0, sticky="ew", pady=(4, 4))

        bar = ttk.Frame(outer)
        bar.grid(row=6, column=0, sticky="ew", pady=(6, 0))
        bar.columnconfigure(2, weight=1)
        self.open_file_btn = ttk.Button(
            bar, text="打开输出文件", command=self._open_output_file, state="disabled"
        )
        self.open_file_btn.grid(row=0, column=0, padx=(0, 6))
        self.open_folder_btn = ttk.Button(
            bar, text="打开所在文件夹", command=self._open_output_folder, state="disabled"
        )
        self.open_folder_btn.grid(row=0, column=1, padx=(0, 6))
        self.start_btn = ttk.Button(bar, text="开始", width=10, command=self._on_start)
        self.start_btn.grid(row=0, column=3, padx=(0, 6))
        self.close_btn = ttk.Button(bar, text="关闭", width=9, command=self._on_close)
        self.close_btn.grid(row=0, column=4)

    def _new_param_frame(self, host: ttk.Frame, key: str) -> ttk.Frame:
        frame = ttk.Frame(host)
        frame.columnconfigure(1, weight=1)
        frame.grid(row=0, column=0, sticky="nsew")
        self._param_frames[key] = frame
        return frame

    @staticmethod
    def _row_label(frame: ttk.Frame, text: str, row: int) -> None:
        ttk.Label(frame, text=text, width=12, anchor="w").grid(
            row=row, column=0, sticky="w", padx=(0, 6), pady=4
        )

    @staticmethod
    def _row_hint(
        frame: ttk.Frame,
        text: str,
        row: int,
        *,
        column: int = 2,
        columnspan: int = 1,
        padx: tuple[int, int] = (8, 0),
        pady: int = 4,
    ) -> None:
        ttk.Label(
            frame,
            text=text,
            foreground="#6B7280",
            wraplength=270,
            justify="left",
        ).grid(
            row=row,
            column=column,
            columnspan=columnspan,
            sticky="w",
            padx=padx,
            pady=pady,
        )

    def _build_param_frames(self, host: ttk.Frame) -> None:
        # ---------- 压缩 ----------
        frame = self._new_param_frame(host, "compress")
        self._row_label(frame, "图片 DPI", 0)
        ttk.Entry(frame, textvariable=self.compress_dpi_var, width=10).grid(
            row=0, column=1, sticky="w", padx=(4, 0), pady=4
        )
        self._row_hint(frame, "36–1200；高于该 DPI 的图片会被重压缩", 0)
        self._row_label(frame, "图片质量", 1)
        ttk.Entry(frame, textvariable=self.compress_quality_var, width=10).grid(
            row=1, column=1, sticky="w", padx=(4, 0), pady=4
        )
        self._row_hint(frame, "1–100；数值越小通常文件越小", 1)
        self._row_hint(
            frame,
            "页面、中文文字与可选中文本会保留；仅尝试重压缩高分辨率图片。",
            2,
            column=1,
            columnspan=2,
            padx=(4, 0),
            pady=(4, 2),
        )

        # ---------- 旋转 ----------
        frame = self._new_param_frame(host, "rotate")
        self._row_label(frame, "旋转角度", 0)
        self.rotate_combo = ttk.Combobox(
            frame,
            textvariable=self.rotate_angle_var,
            values=("90", "180", "270"),
            state="readonly",
            width=8,
        )
        self.rotate_combo.grid(row=0, column=1, sticky="w", padx=(4, 0), pady=4)
        self._row_hint(frame, "顺时针旋转全部页面（90 表示向右转 90°）", 0)
        self._row_hint(
            frame,
            "页面内容与页数不变；仅修改每页的显示旋转角度。",
            1,
            column=1,
            columnspan=2,
            padx=(4, 0),
            pady=(4, 2),
        )

        # ---------- 添加水印 ----------
        frame = self._new_param_frame(host, "watermark")
        self._row_label(frame, "水印文字", 0)
        ttk.Entry(frame, textvariable=self.watermark_text_var, width=24).grid(
            row=0, column=1, sticky="ew", padx=(4, 0), pady=4
        )
        self._row_hint(frame, "支持中文，例如「内部资料」", 0)
        self._row_label(frame, "透明度", 1)
        opacity_box = ttk.Frame(frame)
        opacity_box.grid(row=1, column=1, sticky="w", padx=(4, 0), pady=4)
        self.opacity_scale = ttk.Scale(
            opacity_box,
            from_=0.05,
            to=1.0,
            orient="horizontal",
            variable=self.opacity_var,
            command=self._on_opacity_scale,
            length=170,
        )
        self.opacity_scale.grid(row=0, column=0, sticky="w")
        self.opacity_entry = ttk.Entry(
            opacity_box, textvariable=self.opacity_text_var, width=6
        )
        self.opacity_entry.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self.opacity_entry.bind("<FocusOut>", self._on_opacity_entry)
        self.opacity_entry.bind("<Return>", self._on_opacity_entry)
        self._row_hint(frame, "0.05–1.00；越小越淡", 1)
        self._row_label(frame, "字号", 2)
        ttk.Entry(frame, textvariable=self.fontsize_var, width=8).grid(
            row=2, column=1, sticky="w", padx=(4, 0), pady=4
        )
        self._row_hint(frame, "默认 48（磅）", 2)
        ttk.Checkbutton(
            frame, text="对角倾斜排列（45°）", variable=self.diagonal_var
        ).grid(row=3, column=1, columnspan=2, sticky="w", padx=(4, 0), pady=(4, 2))

        # ---------- 加密 ----------
        frame = self._new_param_frame(host, "encrypt")
        self._row_label(frame, "打开密码", 0)
        ttk.Entry(
            frame,
            textvariable=self.encrypt_password_var,
            width=24,
            show="*",
        ).grid(row=0, column=1, sticky="ew", padx=(4, 0), pady=4)
        self._row_hint(frame, "必填；打开加密 PDF 时需要输入", 0)
        self._row_label(frame, "确认密码", 1)
        ttk.Entry(
            frame,
            textvariable=self.encrypt_confirm_var,
            width=24,
            show="*",
        ).grid(row=1, column=1, sticky="ew", padx=(4, 0), pady=4)
        self._row_hint(frame, "请再次输入同一密码", 1)
        self._row_label(frame, "加密算法", 2)
        ttk.Label(frame, text="AES-256（本地加密）").grid(
            row=2, column=1, sticky="w", padx=(4, 0), pady=4
        )
        self._row_hint(frame, "所有者密码默认与打开密码相同", 2)
        self._row_hint(
            frame,
            "请妥善保管密码：本工具不保存密码，密码丢失后无法恢复。",
            3,
            column=1,
            columnspan=2,
            padx=(4, 0),
            pady=(4, 2),
        )

        # ---------- 解密 ----------
        frame = self._new_param_frame(host, "decrypt")
        self._row_label(frame, "打开密码", 0)
        ttk.Entry(
            frame,
            textvariable=self.decrypt_password_var,
            width=24,
            show="*",
        ).grid(row=0, column=1, sticky="ew", padx=(4, 0), pady=4)
        self._row_hint(frame, "输入打开密码；输出文件不带密码", 0)
        self._row_hint(
            frame,
            "仅用于解密你有权处理的 PDF。密码错误或文件未加密时会明确提示，且不会生成输出文件。",
            1,
            column=1,
            columnspan=2,
            padx=(4, 0),
            pady=(4, 2),
        )

        # ---------- 提取页面 ----------
        frame = self._new_param_frame(host, "extract")
        self._row_label(frame, "页面范围", 0)
        ttk.Entry(frame, textvariable=self.extract_spec_var, width=24).grid(
            row=0, column=1, sticky="ew", padx=(4, 0), pady=4
        )
        self._row_hint(frame, "示例：1,3-5（页码从 1 开始）", 0)
        self._row_hint(
            frame,
            "按填写顺序输出；重复页只保留一次，例如 3,1,3 → 第 3、1 页。",
            1,
            column=1,
            columnspan=2,
            padx=(4, 0),
            pady=(4, 2),
        )

        # ---------- 重排页面 ----------
        frame = self._new_param_frame(host, "reorder")
        self._row_label(frame, "页面顺序", 0)
        ttk.Entry(frame, textvariable=self.reorder_spec_var, width=24).grid(
            row=0, column=1, sticky="ew", padx=(4, 0), pady=4
        )
        self._row_hint(frame, "示例：3,1,2；可只选取部分页", 0)
        self._row_hint(
            frame,
            "页面号不得重复；未列出的页会被丢弃，原 PDF 不受影响。",
            1,
            column=1,
            columnspan=2,
            padx=(4, 0),
            pady=(4, 2),
        )

    # ==================================================================
    # 窗口/字段辅助
    # ==================================================================
    def _center_on_parent(self) -> None:
        try:
            width, height = self._fit_width, self._fit_height
            screen_w, screen_h = self.winfo_screenwidth(), self.winfo_screenheight()
            width = min(width, max(320, screen_w))
            height = min(height, max(240, screen_h))
            parent = self._parent
            if (
                parent is not None
                and int(parent.winfo_viewable())
                and int(parent.winfo_width()) > 1
                and int(parent.winfo_height()) > 1
            ):
                x = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
                y = parent.winfo_rooty() + (parent.winfo_height() - height) // 2
            else:
                x = (screen_w - width) // 2
                y = (screen_h - height) // 2
            x = max(0, min(x, max(0, screen_w - width)))
            y = max(0, min(y, max(0, screen_h - height)))
            self.geometry(f"{width}x{height}+{x}+{y}")
        except tk.TclError:
            pass

    def _initial_directory(self, preferred: str | None = None) -> str:
        candidates: list[str] = []
        if preferred:
            candidates.append(str(preferred))
        current = _trim_path(self.input_var.get())
        if current:
            candidates.append(str(Path(current).expanduser().parent))
        if self._default_dir:
            candidates.append(self._default_dir)
        candidates.append(os.getcwd())
        try:
            candidates.append(str(Path.home()))
        except Exception:  # noqa: BLE001
            pass
        for candidate in candidates:
            if candidate and os.path.isdir(candidate):
                return candidate
        return ""

    def _op_key(self) -> str:
        return _OP_KEY_BY_DISPLAY.get(str(self.op_var.get()).strip(), "")

    def _on_operation_selected(self, _event=None) -> None:
        self._on_operation_changed(force_output=True)

    def _on_operation_changed(self, *, force_output: bool) -> None:
        key = self._op_key()
        if key not in self._param_frames:
            return
        for frame_key, frame in self._param_frames.items():
            if frame_key == key:
                frame.grid()
            else:
                frame.grid_remove()
        if force_output:
            self._refresh_default_output(force=True)

    def _browse_input(self) -> None:
        preferred = ""
        current = _trim_path(self.input_var.get())
        if current:
            preferred = str(Path(current).expanduser().parent)
        kwargs: dict[str, Any] = {
            "parent": self,
            "title": "选择 PDF 文件",
            "filetypes": [("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        }
        initial = self._initial_directory(preferred or None)
        if initial:
            kwargs["initialdir"] = initial
        try:
            selected = filedialog.askopenfilename(**kwargs)
        except tk.TclError:
            selected = ""
        if selected:
            self.input_var.set(os.path.normpath(selected))
            self._on_input_changed(force_output=True)

    def _on_input_return(self, _event=None):
        self._on_input_changed(force_output=True)
        return "break"

    def _on_input_focus_out(self, _event=None) -> None:
        self._on_input_changed(force_output=False)

    def _on_input_changed(self, *, force_output: bool) -> None:
        raw = _trim_path(self.input_var.get())
        if not raw:
            self.info_var.set("请选择要处理的 PDF 文件。")
            return
        path = Path(raw).expanduser()
        if not path.exists():
            self.info_var.set("文件不存在，请检查路径。")
            return
        try:
            info = pdf_tools.describe_pdf(path)
        except Exception as exc:  # noqa: BLE001
            self.info_var.set(f"无法读取：{str(exc)[:140]}")
            return
        pages = int(info.get("pages", 0) or 0)
        if info.get("needs_password"):
            self.info_var.set("已加密：需要打开密码（请先解密后再使用其它操作）")
        elif info.get("encrypted"):
            self.info_var.set(f"已加密（当前可用空密码打开）· 共 {pages} 页")
        else:
            self.info_var.set(f"共 {pages} 页 · 未加密")
        self._refresh_default_output(force=force_output)

    def _refresh_default_output(self, *, force: bool = False) -> None:
        raw_input = _trim_path(self.input_var.get())
        if not raw_input:
            return
        src = Path(raw_input).expanduser()
        if not src.name or src.suffix.lower() != ".pdf":
            return
        key = self._op_key()
        suffix = _OUTPUT_SUFFIX.get(key)
        if not suffix:
            return
        new_default = str(src.with_name(f"{src.stem}{suffix}.pdf"))
        current = _trim_path(self.output_var.get())
        last_auto = self._last_auto_output
        if force or not current or current == last_auto:
            self.output_var.set(new_default)
        self._last_auto_output = new_default

    def _browse_output(self) -> None:
        current = _trim_path(self.output_var.get())
        initial_file = ""
        preferred = ""
        if current:
            out_path = Path(current).expanduser()
            initial_file = out_path.name
            preferred = str(out_path.parent)
        else:
            raw_input = _trim_path(self.input_var.get())
            if raw_input:
                preferred = str(Path(raw_input).expanduser().parent)
        kwargs: dict[str, Any] = {
            "parent": self,
            "title": "选择输出 PDF 文件",
            "defaultextension": ".pdf",
            "filetypes": [("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        }
        if initial_file:
            kwargs["initialfile"] = initial_file
        initial = self._initial_directory(preferred or None)
        if initial:
            kwargs["initialdir"] = initial
        try:
            selected = filedialog.asksaveasfilename(**kwargs)
        except tk.TclError:
            selected = ""
        if selected:
            self.output_var.set(os.path.normpath(selected))
            self._last_auto_output = ""

    def _on_output_edited(self, _event=None) -> None:
        # 用户手工改动输出名后，不再因被动焦点变化覆盖它；切换操作仍会给新默认名。
        self._last_auto_output = ""

    def _on_opacity_scale(self, value) -> None:
        try:
            parsed = float(value)
        except (TypeError, ValueError):
            return
        if 0.05 <= parsed <= 1.0:
            self.opacity_text_var.set(f"{parsed:.2f}")

    def _on_opacity_entry(self, _event=None):
        try:
            parsed = float(str(self.opacity_text_var.get()).strip())
        except (TypeError, ValueError):
            return "break"
        if 0.05 <= parsed <= 1.0:
            self.opacity_var.set(parsed)
            self.opacity_text_var.set(f"{parsed:.2f}")
        return "break"

    # ==================================================================
    # 输入校验
    # ==================================================================
    @staticmethod
    def _read_int(text: str, label: str, low: int, high: int) -> int:
        raw = str(text).strip()
        if not raw:
            raise _InputError(f"{label}不能为空。")
        try:
            value = int(raw)
        except (TypeError, ValueError):
            raise _InputError(f"{label}必须是整数。") from None
        if not (low <= value <= high):
            raise _InputError(f"{label}必须在 {low}–{high} 之间。")
        return value

    def _collect_params(self, op: str) -> dict[str, Any]:
        if op == "compress":
            return {
                "image_dpi": self._read_int(self.compress_dpi_var.get(), "图片 DPI", 36, 1200),
                "image_quality": self._read_int(
                    self.compress_quality_var.get(), "图片质量", 1, 100
                ),
            }
        if op == "rotate":
            try:
                angle = int(str(self.rotate_angle_var.get()).strip())
            except (TypeError, ValueError):
                raise _InputError("旋转角度必须是 90、180 或 270。") from None
            if angle not in (90, 180, 270):
                raise _InputError("旋转角度必须是 90、180 或 270。")
            return {"angle": angle}
        if op == "watermark":
            text = str(self.watermark_text_var.get()).strip()
            if not text:
                raise _InputError("水印文字不能为空。")
            try:
                opacity = float(str(self.opacity_text_var.get()).strip())
            except (TypeError, ValueError):
                raise _InputError("水印透明度必须是 0.05–1.0 之间的数值。") from None
            if not math.isfinite(opacity) or not (0.05 <= opacity <= 1.0):
                raise _InputError("水印透明度必须在 0.05–1.0 之间。")
            try:
                fontsize = float(str(self.fontsize_var.get()).strip())
            except (TypeError, ValueError):
                raise _InputError("水印字号必须是大于 0 的数值。") from None
            if not math.isfinite(fontsize) or fontsize <= 0:
                raise _InputError("水印字号必须是大于 0 的数值。")
            return {
                "text": text,
                "opacity": opacity,
                "fontsize": fontsize,
                "diagonal": bool(self.diagonal_var.get()),
            }
        if op == "encrypt":
            password = self.encrypt_password_var.get()
            if password == "":
                raise _InputError("打开密码不能为空。")
            if self.encrypt_confirm_var.get() != password:
                raise _InputError("两次输入的密码不一致，请重新输入。")
            return {"password": password}
        if op == "decrypt":
            password = self.decrypt_password_var.get()
            if password == "":
                raise _InputError("请输入打开密码。")
            return {"password": password}
        if op == "extract":
            spec = str(self.extract_spec_var.get()).strip()
            if not spec:
                raise _InputError("页面范围不能为空，例如 1,3-5。")
            return {"page_spec": spec}
        if op == "reorder":
            spec = str(self.reorder_spec_var.get()).strip()
            if not spec:
                raise _InputError("页面顺序不能为空，例如 3,1,2。")
            return {"order_spec": spec}
        raise _InputError("请选择要执行的 PDF 操作。")

    def _validate_start_input(self, op: str) -> tuple[Path, dict]:
        raw = _trim_path(self.input_var.get())
        if not raw:
            raise _InputError("请选择要处理的 PDF 文件。")
        src = Path(raw).expanduser()
        try:
            info = pdf_tools.describe_pdf(src)
        except pdf_tools.PdfToolError as exc:
            raise _InputError(str(exc)) from exc
        except Exception as exc:  # noqa: BLE001
            raise _InputError(f"无法读取 PDF：{exc}") from exc
        if op != "decrypt" and info.get("needs_password"):
            raise _InputError("该 PDF 已加密，请先解密后再执行其它操作。")
        if op == "decrypt" and not info.get("encrypted"):
            raise _InputError("该 PDF 未加密，无需解密。")
        return src, info

    def _validate_start_output(self, src: Path) -> Path:
        raw = _trim_path(self.output_var.get())
        if not raw:
            self._refresh_default_output(force=True)
            raw = _trim_path(self.output_var.get())
        if not raw:
            raise _InputError("请选择输出文件。")
        dst = Path(raw).expanduser()
        if dst.suffix.lower() != ".pdf":
            raise _InputError("输出文件扩展名必须为 .pdf，请修改输出文件名。")
        if _same_file(src, dst):
            raise _InputError("输出文件不能与源文件相同，请换一个输出文件名。")
        if dst.exists() and dst.is_dir():
            raise _InputError(f"输出路径是一个文件夹，无法写入 PDF：\n{dst}")
        if not dst.parent.exists():
            raise _InputError(f"输出目录不存在：\n{dst.parent}")
        if not dst.parent.is_dir():
            raise _InputError(f"输出目录无效（不是文件夹）：\n{dst.parent}")
        if dst.exists():
            if not messagebox.askyesno(
                "覆盖确认",
                f"输出文件已存在：\n{dst}\n\n是否覆盖该文件？",
                parent=self,
            ):
                raise _StartCancelled()
        return dst

    # ==================================================================
    # 开始 / 后台线程 / 轮询
    # ==================================================================
    def _on_start(self) -> None:
        if self._running:
            return
        op = ""
        try:
            op = self._op_key()
            if op not in _OP_NAMES:
                raise _InputError("请选择要执行的 PDF 操作。")
            src, info = self._validate_start_input(op)
            params = self._collect_params(op)
            dst = self._validate_start_output(src)
        except _StartCancelled:
            self.status_var.set("已取消：未覆盖现有输出文件。")
            return
        except _InputError as exc:
            self.status_var.set(f"输入有误：{exc}")
            messagebox.showwarning("输入有误", str(exc), parent=self)
            return
        except Exception as exc:  # noqa: BLE001
            # 校验阶段不应吞掉意外异常；给用户可读的中文提示而不是直接崩溃。
            self.status_var.set(f"输入有误：{exc}")
            messagebox.showwarning("输入有误", f"无法开始处理：\n{exc}", parent=self)
            return

        self._current_op = op
        self._current_dst = dst
        self._current_params = params
        self._current_page_count = int(info.get("pages", 0) or 0)
        self._last_output = ""
        self._set_running_ui(True)
        self.status_label.configure(foreground="#374151")
        self.status_var.set(f"正在{_OP_NAMES[op]}…")
        self._emit_log(f"[PDF工具] 开始{_OP_NAMES[op]}：{src.name} → {dst}")

        # 清理上一轮可能残留的结果（正常情况下队列为空）。
        while True:
            try:
                self._result_q.get_nowait()
            except queue.Empty:
                break

        thread = threading.Thread(
            target=self._run_job,
            args=(op, src, dst, dict(params)),
            name="pdf-tools-worker",
            daemon=True,
        )
        self._worker_thread = thread
        try:
            thread.start()
        except Exception as exc:  # noqa: BLE001
            self._on_job_done("error", op, f"无法启动后台处理线程：{exc}")
            return
        self._poll_after_id = self.after(self.POLL_MS, self._poll_results)

    def _set_running_ui(self, running: bool) -> None:
        self._running = bool(running)
        if running:
            self.progress.grid(row=4, column=0, sticky="ew", pady=(8, 0))
            self.start_btn.configure(state="disabled")
            self.close_btn.configure(state="disabled")
            self.open_file_btn.configure(state="disabled")
            self.open_folder_btn.configure(state="disabled")
            try:
                self.progress.start(12)
            except tk.TclError:
                pass
        else:
            try:
                self.progress.stop()
                self.progress.configure(value=0)
                self.progress.grid_remove()
            except tk.TclError:
                pass
            self.start_btn.configure(state="normal")
            self.close_btn.configure(state="normal")

    def _run_job(self, op: str, src: Path, dst: Path, params: dict) -> None:
        """后台线程：只调用纯逻辑并把结果写回队列，绝不操作任何 Tk 对象。"""
        try:
            result = self._dispatch(op, src, dst, params)
        except Exception as exc:  # noqa: BLE001
            message = str(exc).strip() or "未知错误"
            if not isinstance(exc, getattr(pdf_tools, "PdfToolError", Exception)):
                message = f"处理失败：{message}"
            self._result_q.put(("error", op, message))
        else:
            self._result_q.put(("ok", op, result))

    @staticmethod
    def _dispatch(op: str, src: Path, dst: Path, params: dict) -> Any:
        if op == "compress":
            return pdf_tools.compress_pdf(
                src,
                dst,
                image_dpi=params["image_dpi"],
                image_quality=params["image_quality"],
            )
        if op == "rotate":
            return pdf_tools.rotate_pdf(src, dst, angle=params["angle"])
        if op == "watermark":
            return pdf_tools.add_watermark_pdf(
                src,
                dst,
                text=params["text"],
                opacity=params["opacity"],
                fontsize=params["fontsize"],
                diagonal=params["diagonal"],
            )
        if op == "encrypt":
            return pdf_tools.encrypt_pdf(
                src, dst, user_password=params["password"], algorithm="AES-256"
            )
        if op == "decrypt":
            return pdf_tools.decrypt_pdf(src, dst, password=params["password"])
        if op == "extract":
            return pdf_tools.extract_pages(src, dst, page_spec=params["page_spec"])
        if op == "reorder":
            return pdf_tools.reorder_pages(src, dst, order_spec=params["order_spec"])
        raise pdf_tools.PdfToolError(f"未知的 PDF 操作：{op}")

    def _poll_results(self) -> None:
        self._poll_after_id = None
        if self._closed:
            return
        try:
            result = self._result_q.get_nowait()
        except queue.Empty:
            result = None
        if result is not None:
            self._on_job_done(*result)
            return
        thread = self._worker_thread
        if thread is not None and thread.is_alive():
            self._poll_after_id = self.after(self.POLL_MS, self._poll_results)
        else:
            self._on_job_done("error", self._current_op, "后台处理线程意外退出，请重试。")

    # ==================================================================
    # 结果 / 日志 / 打开输出
    # ==================================================================
    def _success_status(self, op: str, payload: Any) -> str:
        if op == "compress":
            data = payload if isinstance(payload, dict) else {}
            src_size = int(data.get("src_size", 0) or 0)
            dst_size = int(data.get("dst_size", 0) or 0)
            ratio = float(data.get("ratio", 0.0) or 0.0)
            return (
                f"压缩完成：原 {_human_size(src_size)} → 新 {_human_size(dst_size)}"
                f" · 压缩至原大小 {ratio * 100:.1f}%"
            )
        if op == "rotate":
            angle = self._current_params.get("angle", "")
            return (
                f"旋转完成：全部 {self._current_page_count} 页顺时针旋转 {angle}°"
            )
        if op == "watermark":
            return f"加水印完成：共 {self._current_page_count} 页"
        if op == "encrypt":
            return (
                f"加密完成：AES-256 · 共 {self._current_page_count} 页，"
                "打开时需要输入密码"
            )
        if op == "decrypt":
            return f"解密完成：共 {self._current_page_count} 页 · 输出文件已移除密码"
        if op == "extract":
            indexes = payload if isinstance(payload, (list, tuple)) else []
            pages = "、".join(str(int(i) + 1) for i in indexes[:20])
            if len(indexes) > 20:
                pages += "…"
            return f"提取页面完成：共 {len(indexes)} 页（第 {pages} 页）"
        if op == "reorder":
            indexes = payload if isinstance(payload, (list, tuple)) else []
            return f"重排页面完成：输出 {len(indexes)} 页（原稿共 {self._current_page_count} 页）"
        return "处理完成"

    def _emit_log(self, message: str, level: str = "INFO") -> None:
        callback = self._log_cb
        if callback is None:
            return
        try:
            callback(message)
            return
        except TypeError:
            # 兼容主窗口的 self._log(level, message) 形式。
            pass
        except Exception:  # noqa: BLE001
            return
        try:
            callback(level, message)
        except Exception:  # noqa: BLE001
            pass

    def _clear_password_fields(self, op: str) -> None:
        if op == "encrypt":
            self.encrypt_password_var.set("")
            self.encrypt_confirm_var.set("")
        elif op == "decrypt":
            self.decrypt_password_var.set("")

    def _on_job_done(self, status: str, op: str, payload: Any) -> None:
        self._set_running_ui(False)
        if status == "ok":
            output = str(self._current_dst) if self._current_dst is not None else ""
            if not output or not Path(output).is_file():
                self._on_job_done("error", op, "处理已完成，但未找到输出文件，请重试。")
                return
            self._last_output = output
            self.open_file_btn.configure(state="normal")
            self.open_folder_btn.configure(state="normal")
            text = self._success_status(op, payload)
            self.status_var.set(text)
            self.status_label.configure(foreground="#15803D")
            self._emit_log(f"[PDF工具] {text}；输出：{output}")
            self._clear_password_fields(op)
            messagebox.showinfo(
                "处理完成",
                f"{text}\n\n输出文件：\n{output}",
                parent=self,
            )
        else:
            message = str(payload or "未知错误")
            self._last_output = ""
            self.open_file_btn.configure(state="disabled")
            self.open_folder_btn.configure(state="disabled")
            self.status_var.set(f"处理失败：{message}")
            self.status_label.configure(foreground="#B91C1C")
            self._emit_log(f"[PDF工具] 处理失败：{message}", level="ERROR")
            messagebox.showerror("处理失败", message, parent=self)

    def _open_output_file(self) -> None:
        if not self._last_output:
            return
        path = Path(self._last_output)
        if not path.is_file():
            messagebox.showwarning("文件不存在", f"输出文件不存在：\n{path}", parent=self)
            return
        try:
            starter = getattr(os, "startfile", None)
            if starter is None:
                raise OSError("当前系统不支持 os.startfile")
            starter(str(path))
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                "无法打开", f"无法打开输出文件：\n{path}\n\n{exc}", parent=self
            )

    def _open_output_folder(self) -> None:
        if not self._last_output:
            return
        folder = Path(self._last_output).parent
        if not folder.is_dir():
            messagebox.showwarning("文件夹不存在", f"输出文件夹不存在：\n{folder}", parent=self)
            return
        try:
            starter = getattr(os, "startfile", None)
            if starter is None:
                raise OSError("当前系统不支持 os.startfile")
            starter(str(folder))
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                "无法打开", f"无法打开所在文件夹：\n{folder}\n\n{exc}", parent=self
            )

    # ==================================================================
    # 关闭
    # ==================================================================
    def _on_close(self) -> None:
        if self._running:
            messagebox.showinfo(
                "正在处理",
                "PDF 任务仍在后台处理中，请等待完成后再关闭窗口。",
                parent=self,
            )
            return
        self._closed = True
        if self._poll_after_id is not None:
            try:
                self.after_cancel(self._poll_after_id)
            except tk.TclError:
                pass
            self._poll_after_id = None
        try:
            self.destroy()
        except tk.TclError:
            pass


def open_pdf_tools_dialog(
    master, log_cb: Callable[..., Any] | None = None, default_dir: str = ""
) -> PdfToolsDialog:
    """创建并返回 PDF 工具对话框（非模态；单例由调用方管理）。"""
    dialog = PdfToolsDialog(master, log_cb=log_cb, default_dir=default_dir)
    try:
        dialog.lift()
        dialog.focus_set()
    except tk.TclError:
        pass
    return dialog
