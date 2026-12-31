"""格式转换（B2+）主窗口：tkinter / ttk 界面层。

约定：
- 所有 Tk 操作都在主线程（定时 after 轮询）；
- ConversionRunner 的 log_fn 只往 queue.Queue 放数据并写文件日志，绝不碰 Tk；
- 后台线程（引擎 / 自检）同样只能通过队列与 UI 通信。
"""
from __future__ import annotations

import os
import queue
import re
import time
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from core import config as config_mod
from core import job as job_mod
from core import logging_setup
from core import registry
from core.runner import ConversionRunner
from ui.queue_model import QueueModel
from ui._v11_helpers import (
    QUEUE_STATE_FILENAME,
    build_state_items,
    delete_queue_state,
    load_queue_state,
    save_queue_state,
)
from ui._history_helpers import (
    append_history,
    build_history_entry,
    history_path,
    latest_success_dir,
    load_history,
)

# tkinterdnd2 是可选依赖：导入失败时退回普通 tk.Tk，按钮添加仍然可用
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    from tkinterdnd2 import COPY as _DND_COPY, REFUSE_DROP as _DND_REFUSE

    _DND_IMPORTED = True
except Exception:  # noqa: BLE001
    TkinterDnD = None  # type: ignore[assignment]
    DND_FILES = None  # type: ignore[assignment]
    _DND_COPY = "copy"
    _DND_REFUSE = "refuse_drop"
    _DND_IMPORTED = False

_BaseTk = TkinterDnD.Tk if _DND_IMPORTED else tk.Tk

APP_TITLE = "格式转换 v1.3 — 本地处理 · 默认离线"
PRIVACY_TEXT = "本地处理 · 联网默认关闭 · 本地 AI 整理已启用"
NO_COMMON_HINT = "当前队列没有共同可用目标（混合类型请分批添加）"
MERGE_HINT = "合并/打包模式：多个文件将合并成一个结果（至少 2 个文件）"
MERGED_MIN_MSG = "合并/打包至少需要两个文件，请再添加文件，或改选单个转换的目标格式。"

# 注册表里的逻辑目标 → 界面显示标签（未列出的用大写）
TARGET_LABELS = {
    "ai_md": "AI 整理（Markdown）",
    "extract": "解压到文件夹",
    "compress": "压缩（JPG）",
    "pdf_split": "拆分为多页 PDF",
    "layout_md": "版面还原（Markdown）",
}

_SCENE_FILETYPES_WORD = [("Word 文档", "*.docx *.doc *.rtf *.odt"), ("所有文件", "*.*")]
_SCENE_FILETYPES_IMAGE = [
    ("图片文件", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp *.gif"),
    ("所有文件", "*.*"),
]
_SCENE_FILETYPES_VIDEO = [
    ("视频 / 音频文件", "*.mp4 *.mov *.mkv *.avi *.wmv *.flv *.webm *.m4v *.ts *.mpg *.mpeg *.mp3 *.wav *.flac *.m4a *.aac *.ogg"),
    ("所有文件", "*.*"),
]
_SCENE_FILETYPES_PDF = [("PDF 文件", "*.pdf"), ("所有文件", "*.*")]
_SCENE_FILETYPES_ALL = [("所有文件", "*.*")]
_SCENE_FILETYPES_OCR = [
    ("图片或 PDF", "*.png *.jpg *.jpeg *.webp *.bmp *.tif *.tiff *.pdf"),
    ("所有文件", "*.*"),
]
_SCENE_FILETYPES_LAYOUT = [
    ("图片或 PDF", "*.png *.jpg *.jpeg *.webp *.bmp *.tif *.tiff *.pdf"),
    ("所有文件", "*.*"),
]

# (按钮文字, 目标逻辑值, 是否合并, filetypes, 文件对话框标题)
_SCENES = [
    ("Word→PDF", "pdf", False, _SCENE_FILETYPES_WORD, "Word → PDF — 选择文档"),
    ("图片→一个 PDF", "pdf", True, _SCENE_FILETYPES_IMAGE, "图片 → 一个 PDF — 选择图片（至少两张）"),
    ("视频→MP3", "mp3", False, _SCENE_FILETYPES_VIDEO, "视频 → MP3 — 选择视频"),
    ("PDF→PNG", "png", False, _SCENE_FILETYPES_PDF, "PDF → PNG — 选择 PDF"),
    ("合并 PDF", "pdf", True, _SCENE_FILETYPES_PDF, "合并 PDF — 选择至少两个 PDF（按队列顺序合并）"),
    ("打包 ZIP", "zip", True, _SCENE_FILETYPES_ALL, "打包 ZIP — 选择至少两个要打包的文件"),
    ("OCR 识别", "txt", False, _SCENE_FILETYPES_OCR, "OCR 识别 — 选择图片或扫描 PDF（本地 RapidOCR）"),
    ("版面还原", "layout_md", False, _SCENE_FILETYPES_LAYOUT, "版面还原 — 选择图片或扫描 PDF（标题/表格→Markdown）"),
]


# ---------- 小工具 ----------
def _human_size(num: float | int) -> str:
    try:
        size = float(num)
    except (TypeError, ValueError):
        return "—"
    if size < 0:
        return "—"
    units = ("B", "KB", "MB", "GB", "TB")
    idx = 0
    while size >= 1024 and idx < len(units) - 1:
        size /= 1024.0
        idx += 1
    if idx == 0:
        return f"{int(size)} B"
    return f"{size:.1f} {units[idx]}"


def _one_line(text: str, limit: int = 110) -> str:
    """把多行说明压成单行并截断，用于队列「说明」列。"""
    s = " ".join(str(text or "").split())
    if len(s) > limit:
        return s[: max(0, limit - 1)] + "…"
    return s


def _split_drop_data(data: str) -> list[str]:
    """容错拆分 tkdnd 的 %D：花括号内整体保留（可含空格），括号外用空白分隔。

    与 Tcl 的 splitlist 不同，这里不解释反斜杠转义，因此未加花括号的
    Windows 路径（C:\\a\\b.docx）不会丢失反斜杠。
    """
    items: list[str] = []
    buf: list[str] = []
    i = 0
    n = len(data)

    def flush() -> None:
        token = "".join(buf).strip()
        buf.clear()
        if token:
            items.append(token)

    while i < n:
        ch = data[i]
        if ch == "{":
            flush()
            j = data.find("}", i + 1)
            if j == -1:
                token = data[i + 1:].strip()
                if token:
                    items.append(token)
                break
            token = data[i + 1:j]
            if token:
                items.append(token)
            i = j + 1
        elif ch == '"':
            flush()
            j = data.find('"', i + 1)
            if j == -1:
                token = data[i + 1:].strip()
                if token:
                    items.append(token)
                break
            token = data[i + 1:j]
            if token:
                items.append(token)
            i = j + 1
        elif ch.isspace():
            flush()
            i += 1
        else:
            buf.append(ch)
            i += 1
    flush()
    return items


def _clean_path(value) -> str:
    return str(value or "").strip().strip('"').strip()


def _first_existing(candidates) -> str:
    for cand in candidates:
        path = _clean_path(cand)
        if path and os.path.exists(path):
            return path
    return ""


def _start_menu_candidates(patterns) -> list[str]:
    """在开始菜单里找快捷方式（.lnk 可直接 os.startfile）。"""
    found: list[str] = []
    roots: list[str] = []
    for env_key in ("ProgramData", "APPDATA"):
        base = os.environ.get(env_key, "")
        if base:
            roots.append(os.path.join(base, "Microsoft", "Windows", "Start Menu", "Programs"))
    for root in roots:
        if not os.path.isdir(root):
            continue
        for pattern in patterns:
            try:
                for path in sorted(Path(root).glob(pattern)):
                    if path.exists():
                        found.append(str(path))
            except (OSError, ValueError):
                continue
    return found


class MainWindow(_BaseTk):  # type: ignore[misc,valid-type]
    _POLL_MS = 120
    _LOG_MAX_LINES = 5000

    def __init__(self) -> None:
        # ---------- 根窗口（优先 tkinterdnd2 的 Tk；tkdnd 动态库失败时降级） ----------
        self._dnd_ok = False
        if _DND_IMPORTED:
            try:
                super().__init__()
                self._dnd_ok = True
            except tk.TclError:
                # 根窗口已经建好、只是 tkdnd 扩展加载失败：继续用普通 Tk 窗口
                try:
                    self.winfo_exists()
                    self._dnd_ok = False
                except Exception:
                    raise
        else:
            super().__init__()

        if not _DND_IMPORTED:
            self._dnd_status_text = "拖拽不可用（未安装 tkinterdnd2），请用按钮添加"
        elif not self._dnd_ok:
            self._dnd_status_text = "拖拽不可用（tkinterdnd2 初始化失败），请用按钮添加"
        else:
            self._dnd_status_text = ""

        # ---------- 状态 ----------
        self._closing = False
        self._busy = False
        self._root_dnd_ok = False
        self._drop_dedupe = None
        self._after_id: str | None = None
        self._target = ""
        self._merge = False
        self._scene_target = ""
        self._scene_merge = False
        self._common_targets: list[str] = []
        self._targets_display_to_value: dict[str, str] = {}
        self._last_opened_dir = ""
        self._last_dir = ""
        self._size_cache: dict[str, str] = {}
        self._health_dialog = None
        self._pdf_tools_dialog = None
        self._youtube_dialog = None
        self._webmd_dialog = None
        self._history_dialog = None
        self._top_layout_mode = ""
        self._scene_style_now = "TButton"
        self._scene_metrics_ready = False
        self._scene_w_default = 0
        self._scene_w_compact = 0
        self._files_metrics_ready = False
        self._files_tools_compact = False
        self._files_w_default = 0
        self._files_w_compact = 0

        self._cfg = config_mod.load()
        self._log_queue: "queue.Queue[tuple[str, str]]" = queue.Queue()
        self._runner = ConversionRunner(self._runner_log)
        self.queue_model = QueueModel()
        self._SCENES = _SCENES

        # ---------- 窗口 ----------
        self.title(APP_TITLE)
        # 窗口/任务栏图标（与桌面快捷方式同一套自制图标）
        try:
            from pathlib import Path as _Path
            _ico = _Path(__file__).resolve().parent.parent.parent / "assets" / "app.ico"
            if _ico.exists():
                self.iconbitmap(str(_ico))
        except Exception:
            pass
        self.minsize(940, 620)
        saved_geom = str(self._cfg.get("window_geometry") or "").strip()
        valid_geom = bool(re.match(r"^\d+x\d+([+-]\d+[+-]\d+)?$", saved_geom))
        if valid_geom:
            try:
                self.geometry(saved_geom)
            except tk.TclError:
                valid_geom = False
        if not valid_geom:
            self.geometry("1080x720")

        # ---------- 变量 ----------
        self.status_var = tk.StringVar(master=self, value="就绪")
        self.queue_info_var = tk.StringVar(master=self, value="队列为空")
        self.target_display_var = tk.StringVar(master=self, value="")
        self.target_hint_var = tk.StringVar(master=self, value="")
        self.out_dir_var = tk.StringVar(
            master=self, value=str(self._cfg.get("last_output_dir") or "")
        )
        self.progress_var = tk.DoubleVar(master=self, value=0.0)
        self.progress_counts_var = tk.StringVar(master=self, value="0 / 0")
        self.current_var = tk.StringVar(master=self, value="当前文件：—")
        self.queue_header_var = tk.StringVar(
            master=self,
            value="待转换文件（可将文件拖入列表）" if self._dnd_ok else "待转换文件",
        )

        # ---------- 界面 ----------
        self._build_ui()
        self._bind_dnd()
        self._bind_paste()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        if not valid_geom:
            self._center_on_screen()
        self.update_idletasks()

        # 初始状态：取消按钮禁用、目标下拉按空队列置灰
        self._set_busy_ui(False)
        self._measure_scene_widths()

        self._log(
            "INFO",
            "格式转换 v1.3 已就绪：本地处理、联网默认关闭、本地 AI 整理已启用（纯本机 Ollama，"
            "图片/扫描 PDF→结构化 Markdown）；另有 网页/GitHub→Markdown、版面还原（Docling）与 OCR 识别。",
        )
        if self._dnd_status_text:
            self._log("WARN", self._dnd_status_text)
            self._set_status(self._dnd_status_text)
        else:
            self._set_status("就绪：可将文件 / 文件夹拖入队列，或点击「添加文件」/「添加文件夹」。")
        # 恢复上次未完成队列（必须在界面构建完成之后）
        self._restore_queue_state()

    # ==================================================================
    # 界面构建
    # ==================================================================
    def _build_ui(self) -> None:
        style = ttk.Style(self)
        try:
            style.configure("Hint.TLabel", foreground="#8A4B08")
            style.configure("Treeview", rowheight=24)
            # 场景按钮 / 文件行工具按钮在窄窗口（150% 缩放下 940 宽）的紧凑样式：仅缩小字号
            style.configure("SceneCompact.TButton", font=("Microsoft YaHei UI", 8))
        except tk.TclError:
            pass

        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=3)  # 队列
        self.rowconfigure(6, weight=2)  # 日志

        # ---------- 0 顶部：场景按钮 + 隐私标签 ----------
        top = ttk.Frame(self)
        top.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 2))
        top.columnconfigure(0, weight=1)
        self._top_frame = top
        scene_frame = ttk.Frame(top)
        scene_frame.grid(row=0, column=0, sticky="w")
        self._scene_frame = scene_frame
        self._scenario_buttons: list[ttk.Button] = []
        for text, target, merge, filetypes, title in _SCENES:
            btn = ttk.Button(
                scene_frame,
                text=text,
                command=lambda t=target, m=merge, f=filetypes, ti=title: self._run_scene(t, m, ti, f),
            )
            btn.pack(side="left", padx=(0, 3))
            self._scenario_buttons.append(btn)
        # 顶部右侧隐私标签：窄窗口（如 940 宽）放不下时由 _on_top_configure 换到第二行
        self._privacy_label = ttk.Label(top, text=PRIVACY_TEXT, foreground="#374151")
        self._privacy_label.grid(row=0, column=1, sticky="e", padx=(6, 0))
        top.bind("<Configure>", self._on_top_configure)

        # ---------- 1 文件操作行 ----------
        files = ttk.Frame(self)
        files.grid(row=1, column=0, sticky="ew", padx=8, pady=3)
        self._files_frame = files
        self._btn_add_files = ttk.Button(files, text="添加文件", command=self._add_files_dialog)
        self._btn_add_folder = ttk.Button(files, text="添加文件夹", command=self._add_folder_dialog)
        self._btn_remove = ttk.Button(files, text="移除选中", command=self._remove_selected)
        self._btn_clear = ttk.Button(files, text="清空", command=self._clear_queue)
        for btn in (self._btn_add_files, self._btn_add_folder, self._btn_remove, self._btn_clear):
            btn.pack(side="left", padx=(0, 6))
        # v1.1 / v1.2 新入口：放在文件操作行右侧，不新增行（顺序：网页→MD、PDF 工具、YouTube→MD）
        self._btn_youtube = ttk.Button(files, text="YouTube→MD", command=self._open_youtube)
        self._btn_youtube.pack(side="right", padx=(6, 0))
        self._btn_pdf_tools = ttk.Button(files, text="PDF 工具", command=self._open_pdf_tools)
        self._btn_pdf_tools.pack(side="right", padx=(6, 0))
        self._btn_webmd = ttk.Button(files, text="网页→MD", command=self._open_webmd)
        self._btn_webmd.pack(side="right", padx=(6, 0))
        self._tool_buttons = [self._btn_webmd, self._btn_pdf_tools, self._btn_youtube]
        files.bind("<Configure>", self._on_files_configure)

        # ---------- 2 目标格式 / 输出目录 ----------
        opts = ttk.Frame(self)
        opts.grid(row=2, column=0, sticky="ew", padx=8, pady=3)
        opts.columnconfigure(1, weight=1)

        ttk.Label(opts, text="目标格式").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=(0, 4))
        self.target_combo = ttk.Combobox(
            opts,
            state="disabled",
            width=24,
            textvariable=self.target_display_var,
        )
        self.target_combo.grid(row=0, column=1, sticky="w", pady=(0, 4))
        self.target_combo.bind("<<ComboboxSelected>>", self._on_target_selected)
        self.target_hint_label = ttk.Label(
            opts,
            textvariable=self.target_hint_var,
            style="Hint.TLabel",
            wraplength=560,
            justify="left",
        )
        self.target_hint_label.grid(row=0, column=2, sticky="w", padx=(10, 0), pady=(0, 4))

        ttk.Label(opts, text="输出到").grid(row=1, column=0, sticky="w", padx=(0, 6))
        out_row = ttk.Frame(opts)
        out_row.grid(row=1, column=1, columnspan=2, sticky="ew")
        out_row.columnconfigure(0, weight=1)
        self.out_entry = ttk.Entry(out_row, textvariable=self.out_dir_var)
        self.out_entry.grid(row=0, column=0, sticky="ew")
        self._btn_browse_out = ttk.Button(out_row, text="浏览…", width=8, command=self._browse_out_dir)
        self._btn_browse_out.grid(row=0, column=1, padx=(6, 0))
        self._btn_clear_out = ttk.Button(out_row, text="清空", width=6, command=self._clear_out_dir)
        self._btn_clear_out.grid(row=0, column=2, padx=(6, 0))
        ttk.Label(out_row, text="留空 = 输出到每个源文件所在文件夹", foreground="#6B7280").grid(
            row=0, column=3, sticky="w", padx=(10, 0)
        )

        # ---------- 3 队列 ----------
        qframe = ttk.Frame(self)
        qframe.grid(row=3, column=0, sticky="nsew", padx=8, pady=3)
        qframe.columnconfigure(0, weight=1)
        qframe.rowconfigure(1, weight=1)
        qhead = ttk.Frame(qframe)
        qhead.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 2))
        qhead.columnconfigure(0, weight=1)
        ttk.Label(qhead, textvariable=self.queue_header_var).grid(row=0, column=0, sticky="w")
        ttk.Label(qhead, textvariable=self.queue_info_var, foreground="#374151").grid(
            row=0, column=1, sticky="e"
        )
        self.tree = ttk.Treeview(
            qframe,
            columns=("name", "type", "size", "status", "engine", "detail"),
            show="headings",
            height=8,
            selectmode="extended",
        )
        self._configure_tree()
        self.tree.grid(row=1, column=0, sticky="nsew")
        qvsb = ttk.Scrollbar(qframe, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=qvsb.set)
        qvsb.grid(row=1, column=1, sticky="ns")
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Delete>", lambda _e: self._remove_selected())

        # ---------- 4 进度 ----------
        pframe = ttk.Frame(self)
        pframe.grid(row=4, column=0, sticky="ew", padx=8, pady=(2, 3))
        pframe.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(
            pframe, maximum=100, mode="determinate", variable=self.progress_var
        )
        self.progress.grid(row=0, column=0, sticky="ew")
        ttk.Label(pframe, textvariable=self.progress_counts_var, width=10, anchor="e").grid(
            row=0, column=1, sticky="e", padx=(8, 0)
        )
        ttk.Label(pframe, textvariable=self.current_var, anchor="w").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(2, 0)
        )

        # ---------- 5 操作按钮 ----------
        actions = ttk.Frame(self)
        actions.grid(row=5, column=0, sticky="ew", padx=8, pady=3)
        self._actions_frame = actions
        self._btn_start = ttk.Button(actions, text="开始转换", width=10, command=self._start)
        self._btn_cancel = ttk.Button(actions, text="取消", width=6, command=self._cancel, state="disabled")
        self._btn_open_out = ttk.Button(actions, text="打开输出文件夹", command=self._open_output_folder)
        self._btn_history = ttk.Button(actions, text="历史", command=self._open_history)
        self._btn_health = ttk.Button(actions, text="自检", command=self._open_health)
        self._btn_settings = ttk.Button(actions, text="设置", command=self._open_settings)
        self._btn_pdf24 = ttk.Button(actions, text="打开 PDF24", command=self._open_pdf24)
        self._btn_umi = ttk.Button(actions, text="打开 Umi-OCR", command=self._open_umi)
        for btn in (
            self._btn_start,
            self._btn_cancel,
            self._btn_open_out,
            self._btn_history,
            self._btn_health,
            self._btn_settings,
            self._btn_pdf24,
            self._btn_umi,
        ):
            btn.pack(side="left", padx=(0, 6))

        # ---------- 6 日志 ----------
        lframe = ttk.Frame(self)
        lframe.grid(row=6, column=0, sticky="nsew", padx=8, pady=3)
        lframe.columnconfigure(0, weight=1)
        lframe.rowconfigure(1, weight=1)
        lhead = ttk.Frame(lframe)
        lhead.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 2))
        lhead.columnconfigure(0, weight=1)
        ttk.Label(lhead, text="日志").grid(row=0, column=0, sticky="w")
        log_btns = ttk.Frame(lhead)
        log_btns.grid(row=0, column=1, sticky="e")
        self._btn_copy_log = ttk.Button(log_btns, text="复制日志", command=self._copy_log)
        self._btn_export_log = ttk.Button(log_btns, text="导出日志", command=self._export_log)
        self._btn_clear_log = ttk.Button(log_btns, text="清空日志", command=self._clear_log)
        for btn in (self._btn_copy_log, self._btn_export_log, self._btn_clear_log):
            btn.pack(side="left", padx=(6, 0))
        self.log_text = tk.Text(
            lframe,
            height=10,
            state="disabled",
            wrap="word",
            font=("Consolas", 9),
            relief="solid",
            borderwidth=1,
            padx=6,
            pady=4,
            undo=False,
        )
        self.log_text.tag_configure("WARN", foreground="#B45309")
        self.log_text.tag_configure("ERROR", foreground="#B91C1C")
        self.log_text.grid(row=1, column=0, sticky="nsew")
        lvsb = ttk.Scrollbar(lframe, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=lvsb.set)
        lvsb.grid(row=1, column=1, sticky="ns")

        # ---------- 7 状态栏 ----------
        self.status_label = ttk.Label(
            self, textvariable=self.status_var, anchor="w", relief="sunken", padding=(6, 2)
        )
        self.status_label.grid(row=7, column=0, sticky="ew", padx=8, pady=(2, 6))

    def _on_top_configure(self, event) -> None:
        self._apply_top_layout(event.width)

    def _on_files_configure(self, event) -> None:
        self._apply_files_layout(event.width)

    def _apply_files_layout(self, width: int) -> None:
        """文件行右侧三个工具按钮（网页→MD / PDF 工具 / YouTube→MD）在窄窗口切紧凑字号。"""
        if not self._files_metrics_ready:
            return
        try:
            w = max(int(width), 1)
            compact = w < self._files_w_default
            if compact == self._files_tools_compact:
                return
            style = "SceneCompact.TButton" if compact else "TButton"
            for btn in self._tool_buttons:
                btn.configure(style=style)
            self._files_tools_compact = compact
        except tk.TclError:
            pass

    def _measure_scene_widths(self) -> None:
        """量出 8 个场景按钮与文件行工具按钮在默认/紧凑样式下的总宽度（供窄窗口自适应）。"""
        buttons = self._scenario_buttons
        if not buttons:
            return
        gaps = 3 * (len(buttons) - 1)
        try:
            for btn in buttons:
                btn.configure(style="TButton")
            self.update_idletasks()
            self._scene_w_default = sum(b.winfo_reqwidth() for b in buttons) + gaps
            for btn in buttons:
                btn.configure(style="SceneCompact.TButton")
            self.update_idletasks()
            self._scene_w_compact = sum(b.winfo_reqwidth() for b in buttons) + gaps
            for btn in buttons:
                btn.configure(style="TButton")
            self.update_idletasks()
            self._scene_style_now = "TButton"
            self._top_layout_mode = ""
            self._scene_metrics_ready = True
            self._apply_top_layout(self._top_frame.winfo_width())

            # 文件行右侧三个工具按钮的默认/紧凑宽度（整行含左侧四个按钮与间距）
            tools = self._tool_buttons
            for btn in tools:
                btn.configure(style="TButton")
            self.update_idletasks()
            self._files_w_default = self._files_frame.winfo_reqwidth()
            for btn in tools:
                btn.configure(style="SceneCompact.TButton")
            self.update_idletasks()
            self._files_w_compact = self._files_frame.winfo_reqwidth()
            for btn in tools:
                btn.configure(style="TButton")
            self.update_idletasks()
            self._files_tools_compact = False
            self._files_metrics_ready = True
            self._apply_files_layout(self._files_frame.winfo_width())
        except tk.TclError:
            pass

    def _apply_top_layout(self, width: int) -> None:
        """顶部区域自适应：

        - 全部放得下：场景按钮一行 + 隐私标签同行右侧（inline，默认样式）；
        - 仅场景按钮放得下：隐私标签换到第二行右对齐（stacked，默认样式）；
        - 默认样式仍放不下（如 940 宽 + 150% 缩放）：场景按钮切紧凑字号，标签第二行。
        """
        if not self._scene_metrics_ready:
            return
        try:
            label_w = self._privacy_label.winfo_reqwidth()
            w = max(int(width), 1)
            if w >= self._scene_w_default + 8 + label_w:
                mode, style = "inline", "TButton"
            elif w >= self._scene_w_default:
                mode, style = "stacked", "TButton"
            else:
                # 紧凑样式（更小的字号）在 940 宽下可放下 8 个按钮
                mode, style = "stacked", "SceneCompact.TButton"
            if mode == self._top_layout_mode and style == self._scene_style_now:
                return
            if style != self._scene_style_now:
                for btn in self._scenario_buttons:
                    btn.configure(style=style)
                self._scene_style_now = style
            self._top_layout_mode = mode
            if mode == "inline":
                self._privacy_label.grid_configure(
                    row=0, column=1, columnspan=1, sticky="e", padx=(6, 0), pady=0
                )
            else:
                self._privacy_label.grid_configure(
                    row=1, column=0, columnspan=2, sticky="e", padx=0, pady=(2, 0)
                )
        except tk.TclError:
            pass

    def _configure_tree(self) -> None:
        spec = (
            ("name", "文件名", 260, 160, "w", True),
            ("type", "类型", 70, 50, "center", False),
            ("size", "大小", 90, 60, "e", False),
            ("status", "状态", 80, 60, "center", False),
            ("engine", "引擎", 140, 80, "w", False),
            ("detail", "说明", 340, 120, "w", True),
        )
        for col, title, width, minwidth, anchor, stretch in spec:
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, minwidth=minwidth, anchor=anchor, stretch=stretch)

    def _bind_dnd(self) -> None:
        if not self._dnd_ok:
            return
        try:
            self.tree.drop_target_register(DND_FILES)
            self.tree.dnd_bind("<<Drop>>", self._on_drop)
        except Exception as exc:  # noqa: BLE001
            self._dnd_ok = False
            self._dnd_status_text = "拖拽不可用（tkinterdnd2 注册失败），请用按钮添加"
            try:
                self.queue_header_var.set("待转换文件")
            except tk.TclError:
                pass
            try:
                logging_setup.write("WARN", f"注册拖拽目标失败：{exc}")
            except Exception:
                pass
            return
        # v1.2：整个主窗口（根窗口）也注册为拖放目标——拖到按钮 / 空白区 / 输出框 / 日志
        # 等任意位置都能入队；队列列表 tree 仍单独注册。tkdnd 只把 <<Drop>> 投递给光标下
        # 最具体的已注册控件（tree 优先于根窗口）；若两级都收到同一次 drop，_on_drop 的
        # 短时去重（相同 data 在 0.4s 内只处理一次）保证不会重复入队。
        self._root_dnd_ok = False
        try:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
            self._root_dnd_ok = True
        except Exception as exc:  # noqa: BLE001
            try:
                logging_setup.write("WARN", f"注册根窗口拖拽目标失败（仅队列列表可拖入）：{exc}")
            except Exception:
                pass

    def _on_drop(self, event):
        """tkinterdnd2 <<Drop>> 回调（主线程）。返回 drop action 字符串。"""
        if self._closing:
            return _DND_REFUSE
        if self._busy or self._runner.is_busy():
            self._set_status("正在转换中，暂不能添加文件")
            return _DND_REFUSE
        data = str(getattr(event, "data", "") or "")
        if not data.strip():
            return _DND_REFUSE
        paths = self._parse_drop_paths(data)
        if not paths:
            return _DND_REFUSE
        # 同一次拖放被 tree 与根窗口两级都收到时只处理第一次（返回同样的 action）
        now = time.monotonic()
        last = self._drop_dedupe
        if last is not None and last[0] == data and (now - last[1]) < 0.4:
            return last[2]
        added = self._add_paths(paths, source="drop")
        action = _DND_COPY if added > 0 else _DND_REFUSE
        # 时间戳在本次处理「结束」时记录：_add_paths 首次探测引擎目标可能耗时 >0.4s，
        # 同一次拖放的重复投递总是紧接着第一次处理返回后到达，仍会被去重窗口覆盖。
        self._drop_dedupe = (data, time.monotonic(), action)
        return action

    # ---------- Ctrl+V：粘贴资源管理器复制的文件 / 文件夹（v1.2） ----------
    def _bind_paste(self) -> None:
        """全局绑定 Ctrl+V（含 Ctrl+Shift+V 的大写 V 键位）；不拦截输入框里的普通文本粘贴。"""
        for seq in ("<Control-v>", "<Control-V>"):
            try:
                self.bind_all(seq, self._on_paste)
            except tk.TclError:
                pass

    def _focus_is_text_input(self) -> bool:
        """当前焦点是否在文本输入类控件（Entry / Text / ttk 输入框 / 下拉框）里。"""
        try:
            widget = self.focus_get()
        except Exception:  # noqa: BLE001
            widget = None
        if widget is None:
            return False
        try:
            return isinstance(widget, (tk.Entry, tk.Text, ttk.Entry, ttk.Combobox))
        except Exception:  # noqa: BLE001
            return False

    def _paste_paths_from_clipboard(self) -> list[str]:
        """剪贴板里的文件列表（CF_HDROP）；没有 / 读取失败返回 []。"""
        try:
            from ui import _clipboard_helpers as clipboard_helpers

            files = clipboard_helpers.read_clipboard_files()
        except Exception:  # noqa: BLE001
            files = []
        if not isinstance(files, (list, tuple)):
            return []
        return [str(p) for p in files if str(p or "").strip()]

    def _on_paste(self, event=None):
        """Ctrl+V：剪贴板有文件 → 入队（返回 "break"）；纯文本留给输入框自己处理。"""
        if self._closing:
            return None
        paths = self._paste_paths_from_clipboard()
        if not paths:
            if self._focus_is_text_input():
                return None  # 输入框里粘贴普通文本：不拦截
            self._set_status("剪贴板里没有文件（请先在资源管理器复制文件或文件夹）")
            return None
        if self._busy or self._runner.is_busy():
            self._set_status("正在转换中，暂不能添加文件")
            return "break"
        self._add_paths(paths, source="paste")
        return "break"

    def _parse_drop_paths(self, data: str) -> list[str]:
        """解析拖拽数据：优先 self.tk.splitlist（处理 {带空格路径}）。

        tkdnd 在 Windows 上对不含空格的路径可能不加花括号，Tcl splitlist 会把
        其中的反斜杠当转义符吃掉；此时退回保留反斜杠的容错拆分。
        """
        parsed: list[str] = []
        try:
            parsed = [str(p) for p in self.tk.splitlist(data)]
        except Exception:
            parsed = []
        if parsed and all(os.path.exists(p) for p in parsed):
            return parsed
        tolerant = _split_drop_data(data)
        parsed_ok = sum(1 for p in parsed if os.path.exists(p))
        tolerant_ok = sum(1 for p in tolerant if os.path.exists(p))
        if tolerant and tolerant_ok >= parsed_ok and tolerant_ok > 0:
            return tolerant
        if parsed:
            return parsed
        return tolerant or [data]

    def _center_on_screen(self) -> None:
        try:
            self.update_idletasks()
            w = self.winfo_width() or 1080
            h = self.winfo_height() or 720
            sw = self.winfo_screenwidth()
            sh = self.winfo_screenheight()
            x = max(0, (sw - w) // 2)
            y = max(0, (sh - h) // 3)
            self.geometry(f"{w}x{h}+{x}+{y}")
        except tk.TclError:
            pass

    # ==================================================================
    # 日志
    # ==================================================================
    @staticmethod
    def _norm_level(level) -> str:
        lvl = str(level or "INFO").upper()
        if lvl == "WARNING":
            return "WARN"
        if lvl not in ("DEBUG", "INFO", "WARN", "ERROR"):
            return "INFO"
        return lvl

    @staticmethod
    def _format_log_line(level: str, msg) -> str:
        return f"[{time.strftime('%H:%M:%S')}] {level:<5} {msg}\n"

    def _append_log_block(self, text: str, tag: str | None = None) -> None:
        if self._closing:
            return
        try:
            widget = self.log_text
            widget.configure(state="normal")
            widget.insert("end", text, (tag,) if tag else ())
            try:
                lines = int(str(widget.index("end-1c")).split(".")[0])
                if lines > self._LOG_MAX_LINES:
                    widget.delete("1.0", f"{lines - self._LOG_MAX_LINES}.0")
            except Exception:
                pass
            widget.see("end")
            widget.configure(state="disabled")
        except tk.TclError:
            pass

    def _log(self, level: str, msg) -> None:
        """界面线程日志：写面板 + 文件日志。"""
        lvl = self._norm_level(level)
        tag = lvl if lvl in ("WARN", "ERROR") else None
        self._append_log_block(self._format_log_line(lvl, msg), tag)
        try:
            logging_setup.write(lvl, str(msg))
        except Exception:
            pass

    def _runner_log(self, level, msg) -> None:
        """后台线程回调：只入队 + 写文件日志，绝不直接操作 Tk。"""
        try:
            self._log_queue.put((str(level), str(msg)))
        except Exception:
            pass
        try:
            logging_setup.write(level, msg)
        except Exception:
            pass

    def _drain_logs(self) -> None:
        while True:
            try:
                level, msg = self._log_queue.get_nowait()
            except queue.Empty:
                break
            except Exception:
                break
            lvl = self._norm_level(level)
            tag = lvl if lvl in ("WARN", "ERROR") else None
            self._append_log_block(self._format_log_line(lvl, msg), tag)

    def _set_status(self, text) -> None:
        try:
            self.status_var.set(str(text))
        except tk.TclError:
            pass

    # ==================================================================
    # 队列显示
    # ==================================================================
    def _row_values(self, job) -> tuple:
        return (
            job.name,
            job.ext.upper(),
            self._size_cache.get(job.id, "—"),
            job.status_text,
            job.engine or "",
            _one_line(job.message, 110),
        )

    def _fill_size_cache(self, jobs) -> None:
        valid = {j.id for j in jobs}
        self._size_cache = {k: v for k, v in self._size_cache.items() if k in valid}
        for job in jobs:
            if job.id in self._size_cache:
                continue
            try:
                self._size_cache[job.id] = _human_size(os.path.getsize(job.src))
            except OSError:
                self._size_cache[job.id] = "—"

    def _refresh_queue(self) -> None:
        """队列成员变化时重建条目，并保留原选中项。"""
        if self._closing:
            return
        try:
            selected = set(self.tree.selection())
            items = self.tree.get_children()
            if items:
                self.tree.delete(*items)
            jobs = list(self.queue_model)
            self._fill_size_cache(jobs)
            for job in jobs:
                self.tree.insert("", "end", iid=job.id, values=self._row_values(job))
            for iid in selected:
                try:
                    if self.tree.exists(iid):
                        self.tree.selection_add(iid)
                except tk.TclError:
                    pass
            # 队列状态提示（扩展名统计）
            if jobs:
                counts = self.queue_model.ext_counts()
                parts = []
                for ext, count in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0])):
                    label = ext.upper() if ext else "无扩展名"
                    parts.append(f"{label} ×{count}")
                self.queue_info_var.set(f"队列：{len(jobs)} 个文件（{'、'.join(parts)}）")
            else:
                self.queue_info_var.set("队列为空")
        except tk.TclError:
            pass

    def _refresh_rows(self) -> None:
        """运行中只更新各行的值，不重建条目（保留选中、不闪烁）。"""
        if self._closing:
            return
        try:
            existing = set(self.tree.get_children())
            jobs = list(self.queue_model)
            if any(job.id not in existing for job in jobs) or len(existing) != len(jobs):
                self._refresh_queue()
                return
            for job in jobs:
                self.tree.item(job.id, values=self._row_values(job))
        except tk.TclError:
            pass

    def _on_tree_double_click(self, event) -> None:
        try:
            iid = self.tree.identify_row(event.y)
        except tk.TclError:
            return
        if not iid:
            return
        job = next((j for j in self.queue_model if j.id == iid), None)
        if job is None:
            return
        if job.status == job_mod.SUCCESS:
            if not job.outputs:
                messagebox.showinfo("没有输出", f"「{job.name}」没有记录输出文件。", parent=self)
                return
            target = job.outputs[0]
            if not os.path.exists(target):
                messagebox.showwarning(
                    "文件不存在",
                    f"输出文件不存在（可能已被移动或删除）：\n{target}",
                    parent=self,
                )
                return
            try:
                os.startfile(target)  # type: ignore[attr-defined]
            except Exception as exc:  # noqa: BLE001
                messagebox.showerror("无法打开", f"无法打开输出：\n{target}\n{exc}", parent=self)
        elif job.status in (job_mod.FAILED, job_mod.CANCELLED, job_mod.SKIPPED):
            detail = job.message or job.status_text
            messagebox.showinfo(
                "任务详情",
                f"文件：{job.src}\n状态：{job.status_text}\n引擎：{job.engine or '—'}\n\n{detail}",
                parent=self,
            )
        else:
            self._set_status(f"「{job.name}」{job.status_text}")

    # ==================================================================
    # 添加 / 移除
    # ==================================================================
    def _initial_dir(self) -> str:
        if self._last_dir and os.path.isdir(self._last_dir):
            return self._last_dir
        try:
            last = str(config_mod.load().get("last_output_dir") or "").strip()
            if last and os.path.isdir(last):
                return last
        except Exception:
            pass
        return ""

    def _with_initialdir(self, kwargs: dict) -> dict:
        initial = self._initial_dir()
        if initial:
            kwargs["initialdir"] = initial
        return kwargs

    def _supported_pattern(self) -> str:
        try:
            exts = sorted({str(e).lower() for e in (registry.capabilities_matrix() or {}).keys() if str(e).strip()})
        except Exception:
            exts = []
        if not exts:
            return "*.*"
        return " ".join(f"*.{ext}" for ext in exts)

    def _add_files_dialog(self) -> None:
        if self._busy or self._runner.is_busy():
            return
        try:
            pattern = self._supported_pattern()
            filetypes = [("支持的文件", pattern), ("所有文件", "*.*")] if pattern != "*.*" else [("所有文件", "*.*")]
            kwargs = self._with_initialdir(
                {"parent": self, "title": "添加文件", "filetypes": filetypes}
            )
            paths = filedialog.askopenfilenames(**kwargs)
        except tk.TclError:
            paths = ()
        if paths:
            self._add_paths(list(paths), source="add")

    def _add_folder_dialog(self) -> None:
        if self._busy or self._runner.is_busy():
            return
        try:
            kwargs = self._with_initialdir(
                {"parent": self, "title": "添加文件夹（递归加入可转换文件）", "mustexist": True}
            )
            folder = filedialog.askdirectory(**kwargs)
        except tk.TclError:
            folder = ""
        if folder:
            self._add_paths([folder], source="add")

    def _add_paths(self, paths, source: str = "add") -> int:
        if self._closing:
            return 0
        if self._busy or self._runner.is_busy():
            self._set_status("正在转换中，暂不能添加文件")
            return 0
        try:
            self.config(cursor="watch")
            self.update_idletasks()
        except tk.TclError:
            pass
        try:
            added = self.queue_model.add_paths(paths)
        finally:
            try:
                self.config(cursor="")
            except tk.TclError:
                pass
        if added:
            first = ""
            try:
                first = str(list(paths)[0])
            except Exception:
                first = ""
            if first:
                try:
                    self._last_dir = first if os.path.isdir(first) else os.path.dirname(os.path.abspath(first))
                except Exception:
                    pass
            self._refresh_queue()
        # 场景选文件 / 普通添加后统一刷新目标（场景目标优先；不可用则提示并清空）
        self._refresh_targets(scene_warning=(source == "scene"))
        if added:
            self._log("INFO", f"已添加 {added} 个文件（队列共 {len(self.queue_model)} 个）")
            if source == "scene" and self._target:
                mode = "（合并/打包模式）" if self._merge else ""
                self._log("INFO", f"场景目标：{self._target_label(self._target)}{mode}")
            self._set_status(f"已添加 {added} 个文件，队列共 {len(self.queue_model)} 个")
        else:
            m = self.queue_model
            msg = "没有新增文件"
            nonexistent = int(getattr(m, "last_nonexistent", 0) or 0)
            if nonexistent:
                msg += (
                    f"：{nonexistent} 个路径不存在或不是本机文件（可能来自压缩包内部或临时位置）。"
                    "请先把压缩包本体拖入并选『解压到文件夹』，或先解压后再添加。"
                )
            if m.last_duplicates:
                msg += f"（跳过重复 {m.last_duplicates} 个）"
            if m.last_unsupported:
                msg += f"（跳过不支持的文件 {m.last_unsupported} 个）"
            if m.last_hidden:
                msg += f"（跳过隐藏/临时文件 {m.last_hidden} 个）"
            self._log("WARN" if nonexistent else "INFO", msg)
            self._set_status(msg)
            # 拖放场景：无效拖放除了状态栏/日志，再明确弹一次中文提示（不假装成功）
            if source == "drop" and nonexistent:
                try:
                    messagebox.showwarning("无法添加拖入的内容", msg, parent=self)
                except Exception:  # noqa: BLE001
                    pass
        if added:
            self._save_queue_state()
        return added

    def _remove_selected(self) -> None:
        if self._busy or self._runner.is_busy():
            return
        chosen = list(self.tree.selection())
        if not chosen:
            self._set_status("请先在队列中选择要移除的文件")
            return
        index_by_id = {job.id: i for i, job in enumerate(self.queue_model)}
        indices = [index_by_id[iid] for iid in chosen if iid in index_by_id]
        removed = self.queue_model.remove(indices)
        if removed:
            self._refresh_queue()
            self._refresh_targets()
            self._log("INFO", f"已从队列移除 {removed} 个文件")
            self._set_status(f"已移除 {removed} 个文件")
            self._save_queue_state()

    def _clear_queue(self) -> None:
        if self._busy or self._runner.is_busy():
            return
        count = len(self.queue_model)
        if not count:
            self._set_status("队列已经是空的")
            return
        self.queue_model.clear()
        self._refresh_queue()
        self._refresh_targets()
        self._log("INFO", f"已清空队列（{count} 个文件）")
        self._set_status("队列已清空")
        self._save_queue_state()

    # ==================================================================
    # 队列记忆（v1.1）：项目根 queue_state.json
    # ==================================================================
    def _queue_state_path(self) -> Path:
        return Path(config_mod.ROOT) / QUEUE_STATE_FILENAME

    def _save_queue_state(self) -> None:
        """把未完成（status != success）的任务原子写入 state 文件；空/全成功则删除。"""
        try:
            items = build_state_items(self.queue_model, default_target=self._target)
            save_queue_state(self._queue_state_path(), items)
        except Exception as exc:  # noqa: BLE001
            try:
                self._log("WARN", f"保存队列记忆失败：{exc}")
            except Exception:
                pass

    def _restore_queue_state(self) -> None:
        """启动时恢复上次未完成队列（统一按 queued 恢复，保留原 target/output_dir）。"""
        try:
            path = self._queue_state_path()
            exists, entries, corrupt = load_queue_state(path)
        except Exception as exc:  # noqa: BLE001
            try:
                self._log("WARN", f"读取队列记忆失败：{exc}")
            except Exception:
                pass
            return
        if not exists:
            return
        if corrupt:
            self._log("WARN", "队列记忆文件损坏，已忽略并删除。")
            try:
                delete_queue_state(path)
            except Exception:
                pass
            return

        restored = 0
        preferred_target = ""
        skipped_success = 0
        for item in entries:
            if str(item.get("status") or "").lower() == job_mod.SUCCESS:
                skipped_success += 1
                continue
            src = str(item.get("src") or "").strip()
            if not src:
                continue
            try:
                if not os.path.isfile(src):
                    continue
            except OSError:
                continue
            job = job_mod.Job(
                src=src,
                target=str(item.get("target") or ""),
                output_dir=str(item.get("output_dir") or ""),
                status=job_mod.QUEUED,
            )
            if self.queue_model.add_job(job):
                restored += 1
                if not preferred_target and job.target:
                    preferred_target = job.target

        if restored <= 0:
            # 全成功 / 条目损坏 / 源文件都已不存在：没有可恢复的任务，清理 state 文件
            try:
                delete_queue_state(path)
            except Exception:
                pass
            if entries and skipped_success != len(entries):
                self._log("INFO", "上次未完成队列的源文件均已不存在，已清理队列记忆。")
            return

        self._refresh_queue()
        if preferred_target:
            self._target = preferred_target
        self._merge = False
        self._refresh_targets()
        text = f"已恢复上次未完成的 {restored} 个任务"
        self._log("INFO", text)
        self._set_status(text)

    # ==================================================================
    # 输出目录
    # ==================================================================
    def _browse_out_dir(self) -> None:
        if self._busy:
            return
        try:
            kwargs: dict = {"parent": self, "title": "选择输出文件夹", "mustexist": False}
            current = self.out_dir_var.get().strip()
            base = current if (current and os.path.isdir(current)) else self._initial_dir()
            if base:
                kwargs["initialdir"] = base
            folder = filedialog.askdirectory(**kwargs)
        except tk.TclError:
            folder = ""
        if folder:
            self.out_dir_var.set(os.path.normpath(folder))
            self._set_status(f"输出目录：{os.path.normpath(folder)}")

    def _clear_out_dir(self) -> None:
        if self._busy:
            return
        self.out_dir_var.set("")
        self._set_status("输出目录已清空：将输出到每个源文件所在文件夹")

    # ==================================================================
    # 目标格式
    # ==================================================================
    @staticmethod
    def _target_label(value: str) -> str:
        v = str(value or "").strip().lower()
        return TARGET_LABELS.get(v, v.upper())

    def _merge_target_ok(self, target: str) -> bool:
        """合并专用目标（如下拉里不出现的 pdf→pdf）是否对当前队列每个文件都有引擎。"""
        target = str(target or "").strip().lower()
        jobs = list(self.queue_model)
        if not target or not jobs:
            return False
        try:
            for job in jobs:
                if not registry.engines_for(job.ext, target):
                    return False
        except Exception:
            return False
        return True

    def _is_target_usable(self, target: str, common: list[str], merge: bool) -> bool:
        if not target:
            return False
        if target in common:
            return True
        return bool(merge) and self._merge_target_ok(target)

    def _refresh_targets(self, refresh: bool = False, scene_warning: bool = False) -> None:
        """根据共同目标刷新下拉框 / 当前目标 / 合并标记 / 提示。"""
        jobs = list(self.queue_model)
        try:
            common = list(self.queue_model.common_targets(refresh=refresh))
        except Exception:
            common = []
        self._common_targets = common

        if not jobs:
            self._target = ""
            self._merge = False
            self._targets_display_to_value = {}
            self.target_combo.configure(values=(), state="disabled")
            self.target_combo.set("")
            self.target_hint_var.set(NO_COMMON_HINT)
            return

        pending = str(self._scene_target or "").strip().lower()
        pending_merge = bool(self._scene_merge)
        prev = str(self._target or "").strip().lower()
        prev_merge = bool(self._merge)

        pending_ok = self._is_target_usable(pending, common, pending_merge)
        warning = ""
        force_empty = False
        sync_jobs = False
        chosen = ""
        merge = False

        if pending:
            if pending_ok:
                chosen, merge = pending, pending_merge
                sync_jobs = True
                self._scene_target = ""
                self._scene_merge = False
            elif scene_warning:
                warning = (
                    f"所选文件没有共同可用的「{self._target_label(pending)}」目标"
                    f"（可能缺少对应引擎，或文件类型不匹配）。\n"
                    f"目标格式已清空，请重新选择目标，或在「自检」中查看引擎状态。"
                )
                self._scene_target = ""
                self._scene_merge = False
                force_empty = True
            else:
                # 场景取消后记下的目标暂不可用：保留待用，当前沿用原选择或回退第一个
                if self._is_target_usable(prev, common, prev_merge):
                    chosen, merge = prev, prev_merge
                elif common:
                    chosen, merge = common[0], False
        else:
            if self._is_target_usable(prev, common, prev_merge):
                chosen, merge = prev, prev_merge
            elif common:
                chosen, merge = common[0], False

        if force_empty:
            chosen, merge = "", False

        self._target = chosen
        self._merge = bool(chosen) and bool(merge)
        if sync_jobs or force_empty:
            # 用户明确用场景切换了目标（或目标被清空）：把未完成任务的目标同步过去，
            # 这样队列记忆里保存的 target 与界面当前选择一致
            for job in self.queue_model:
                if job.status != job_mod.SUCCESS:
                    job.target = chosen

        display_map = {self._target_label(t): t for t in common}
        display = ""
        if chosen:
            display = self._target_label(chosen)
            display_map[display] = chosen
        self._targets_display_to_value = display_map

        self.target_combo.configure(values=[self._target_label(t) for t in common])
        try:
            if common or chosen:
                self.target_combo.configure(state="readonly")
            else:
                self.target_combo.configure(state="disabled")
            self.target_combo.set(display)
            if self._busy:
                self.target_combo.configure(state="disabled")
        except tk.TclError:
            pass

        if self._merge:
            hint = MERGE_HINT
        elif warning:
            hint = "目标已清空：所选文件没有共同可用的目标，请重新选择。"
        elif common:
            hint = ""
        else:
            hint = NO_COMMON_HINT
        self.target_hint_var.set(hint)

        if warning:
            self._log("WARN", warning.replace("\n", " "))
            try:
                messagebox.showwarning("目标不可用", warning, parent=self)
            except tk.TclError:
                pass

    def _on_target_selected(self, _event=None) -> None:
        """用户手动改下拉框：按规则清除合并标记。"""
        if self._busy:
            return
        display = self.target_display_var.get().strip()
        value = self._targets_display_to_value.get(display)
        if not value:
            self._refresh_targets()
            return
        self._target = value
        self._merge = False
        self._scene_target = ""
        self._scene_merge = False
        for job in self.queue_model:
            if job.status != job_mod.SUCCESS:
                job.target = value
        if value in self._common_targets:
            self.target_hint_var.set("")
        else:
            self._refresh_targets()

    # ==================================================================
    # 场景按钮
    # ==================================================================
    def _run_scene(self, target: str, merge: bool, title: str, filetypes) -> None:
        if self._busy or self._runner.is_busy():
            self._set_status("正在转换中，请稍后再使用场景按钮")
            return
        self._scene_target = str(target or "").strip().lower()
        self._scene_merge = bool(merge)
        try:
            kwargs = self._with_initialdir({"parent": self, "title": title, "filetypes": filetypes})
            paths = filedialog.askopenfilenames(**kwargs)
        except tk.TclError:
            paths = ()
        if not paths:
            # 取消：仍记住场景目标，供之后「添加文件」使用；队列里已有的文件若适用则直接应用
            self._refresh_targets(scene_warning=False)
            if self._scene_target:
                self._set_status("已记住场景目标，稍后可用「添加文件」继续")
            elif self._target == str(target).lower() and self._merge == bool(merge):
                self._set_status(f"已切换场景目标：{self._target_label(target)}{'（合并模式）' if merge else ''}")
            else:
                self._set_status("未选择文件")
            return
        self._add_paths(list(paths), source="scene")

    # ==================================================================
    # 开始 / 取消 / 轮询
    # ==================================================================
    def _set_busy_ui(self, busy: bool) -> None:
        busy = bool(busy)
        self._busy = busy
        state = "disabled" if busy else "normal"
        buttons = list(self._scenario_buttons) + [
            self._btn_add_files,
            self._btn_add_folder,
            self._btn_remove,
            self._btn_clear,
            self._btn_start,
            self._btn_browse_out,
            self._btn_clear_out,
        ]
        for btn in buttons:
            try:
                btn.configure(state=state)
            except tk.TclError:
                pass
        try:
            self._btn_cancel.configure(state="normal" if busy else "disabled")
            self.out_entry.configure(state=state)
        except tk.TclError:
            pass
        if busy:
            try:
                self.target_combo.configure(state="disabled")
            except tk.TclError:
                pass
        else:
            self._refresh_targets()

    def _start(self) -> None:
        if self._busy or self._runner.is_busy():
            messagebox.showinfo("正在转换", "当前已有任务在运行，请等待结束或先点击「取消」。", parent=self)
            return
        jobs = list(self.queue_model)
        if not jobs:
            messagebox.showwarning("队列为空", "请先添加要转换的文件。", parent=self)
            return

        target = str(self._target or "").strip().lower()
        if not target:
            messagebox.showwarning("未选择目标", "请先选择目标格式。", parent=self)
            return
        # 防御性再校验一次目标是否仍可用
        if not self._is_target_usable(target, self._common_targets, self._merge):
            self._refresh_targets()
            target = str(self._target or "").strip().lower()
            if not target:
                messagebox.showwarning("目标不可用", "当前目标格式不可用，请重新选择目标格式。", parent=self)
                return

        if self._merge and len(jobs) < 2:
            messagebox.showwarning("无法开始", MERGED_MIN_MSG, parent=self)
            return

        out_dir = self.out_dir_var.get().strip()
        if out_dir:
            try:
                out_path = Path(out_dir)
                if out_path.exists() and not out_path.is_dir():
                    messagebox.showwarning(
                        "输出目录无效",
                        f"输出路径不是文件夹：\n{out_dir}\n\n请重新选择输出目录。",
                        parent=self,
                    )
                    return
            except OSError:
                pass

        merge_mode = bool(self._merge)
        # 清掉未消费的场景记忆，避免影响后续添加
        self._scene_target = ""
        self._scene_merge = False

        for job in jobs:
            job.reset_for_run()
            job.extras = []
            job.target = target
            job.output_dir = out_dir

        # start 前保存：此刻所有任务都是 queued，重开可恢复整批未开始的任务
        self._save_queue_state()
        self._busy = True
        self._set_busy_ui(True)
        try:
            started = self._runner.start(jobs, target, merge=merge_mode)
        except Exception as exc:  # noqa: BLE001
            self._set_busy_ui(False)
            self._log("ERROR", f"启动转换失败：{exc}\n{traceback.format_exc(limit=4)}")
            messagebox.showerror("启动失败", f"启动转换失败：\n{exc}", parent=self)
            return
        if not started:
            self._set_busy_ui(False)
            messagebox.showinfo("正在转换", "当前已有任务在运行，请等待结束或先点击「取消」。", parent=self)
            return

        self._log(
            "INFO",
            f"开始转换：{len(jobs)} 个文件 → {self._target_label(target)}"
            + ("（合并/打包模式）" if merge_mode else "")
            + f"；输出目录：{out_dir or '源文件所在文件夹'}",
        )
        self._refresh_rows()
        self._set_status("转换中…")
        try:
            self.progress_var.set(0.0)
            self.progress_counts_var.set(f"0 / {len(jobs)}")
            self.current_var.set(f"当前文件：{jobs[0].name}")
        except tk.TclError:
            pass
        self._schedule_poll()

    def _schedule_poll(self) -> None:
        if self._closing:
            return
        try:
            self._after_id = self.after(self._POLL_MS, self._poll)
        except tk.TclError:
            self._after_id = None

    def _cancel(self) -> None:
        if not (self._busy or self._runner.is_busy()):
            return
        try:
            self._runner.cancel()
        except Exception as exc:  # noqa: BLE001
            self._log("ERROR", f"取消请求失败：{exc}")
            return
        self._log("WARN", "正在取消当前任务…")
        self._set_status("正在取消当前任务…（等待当前步骤结束）")
        try:
            self._btn_cancel.configure(state="disabled")
        except tk.TclError:
            pass

    def _update_progress(self, final: bool = False) -> None:
        try:
            count, total, cur, running = self._runner.snapshot()
        except Exception:
            return
        try:
            self.progress_counts_var.set(f"{count} / {total}")
            if final or not running:
                self.current_var.set("当前文件：—")
            else:
                self.current_var.set(f"当前文件：{cur}" if cur else "当前文件：—")
            pct = int(float(self._runner.overall) * 100)
            self.progress_var.set(max(0, min(100, pct)))
        except (tk.TclError, TypeError, ValueError):
            pass

    def _poll(self) -> None:
        self._after_id = None
        if self._closing:
            return
        try:
            self._drain_logs()
            self._refresh_rows()
            self._update_progress()
            if self._busy and not self._runner.is_busy():
                self._finalize_run()
                return
        except Exception:  # noqa: BLE001
            try:
                self._log("ERROR", "界面刷新异常：\n" + traceback.format_exc(limit=5))
            except Exception:
                pass
            # 后台已结束但界面收尾出错：至少恢复按钮，不能让窗口卡死
            try:
                if self._busy and not self._runner.is_busy():
                    self._busy = False
                    self._merge = False
                    self._set_busy_ui(False)
                    self._save_queue_state()
            except Exception:
                pass
        if self._busy and not self._closing:
            self._schedule_poll()

    def _finalize_run(self) -> None:
        """后台线程结束后：汇总、保存输出目录、恢复按钮、弹出汇总。"""
        self._drain_logs()
        self._refresh_rows()
        self._update_progress(final=True)
        jobs = list(self._runner.jobs)
        total = len(jobs)
        success_jobs = [j for j in jobs if j.status == job_mod.SUCCESS]
        success = len(success_jobs)
        failed = sum(1 for j in jobs if j.status == job_mod.FAILED)
        cancelled_jobs = sum(1 for j in jobs if j.status == job_mod.CANCELLED)
        skipped = sum(1 for j in jobs if j.status == job_mod.SKIPPED)
        cancelled = bool(getattr(self._runner, "cancelled", False)) or cancelled_jobs > 0

        # 最近一次成功任务的实际输出目录
        actual_dir = ""
        if success_jobs:
            for job in reversed(success_jobs):
                d = str(getattr(job, "output_dir", "") or "").strip()
                if d:
                    actual_dir = d
                    break
            if not actual_dir:
                for job in success_jobs:
                    outputs = list(getattr(job, "outputs", []) or [])
                    if outputs:
                        try:
                            p = Path(outputs[0])
                            actual_dir = str(p if p.is_dir() else p.parent)
                        except Exception:
                            actual_dir = ""
                        if actual_dir:
                            break
            if actual_dir:
                self._last_opened_dir = actual_dir
                try:
                    config_mod.update(last_output_dir=actual_dir)
                except Exception as exc:  # noqa: BLE001
                    self._log("WARN", f"保存上次输出目录失败：{exc}")

        # 先恢复界面，再写日志 / 弹窗
        self._merge = False
        self._after_id = None
        self._set_busy_ui(False)
        # 任务结束：只保留未完成（失败/取消/未开始）的任务，全部成功则删除 state 文件
        self._save_queue_state()
        # v1.2 历史记录（仅主线程）：成功/失败/取消都写一条；清空队列、关闭程序都不删历史
        self._record_history(jobs)

        parts = [f"成功 {success} 个", f"失败 {failed} 个"]
        if cancelled_jobs:
            parts.append(f"已取消 {cancelled_jobs} 个")
        if skipped:
            parts.append(f"已跳过 {skipped} 个")
        summary = f"任务结束：共 {total} 个文件，" + "，".join(parts)
        summary += "；任务被用户取消。" if cancelled else "。"
        self._log("INFO", summary)
        if actual_dir:
            self._log("INFO", f"输出文件夹：{actual_dir}")

        lines = [
            f"共 {total} 个文件",
            f"成功：{success} 个",
            f"失败：{failed} 个",
            f"任务已取消：{'是' if cancelled else '否'}",
        ]
        if skipped:
            lines.append(f"已跳过：{skipped} 个")
        if actual_dir:
            lines.append(f"输出文件夹：{actual_dir}")
        if failed:
            lines.append("失败原因可在队列「说明」列查看，或双击失败行查看详情。")
        body = "\n".join(lines)
        try:
            self._set_status(f"任务结束：成功 {success}，失败 {failed}，已取消：{'是' if cancelled else '否'}")
        except Exception:
            pass
        try:
            if failed or cancelled:
                messagebox.showwarning("转换结束", body, parent=self)
            else:
                messagebox.showinfo("转换完成", body, parent=self)
        except tk.TclError:
            pass

    # ==================================================================
    # 打开输出 / 外部工具
    # ==================================================================
    def _history_path(self) -> Path:
        """历史记录文件：<项目根>/output_history.json（ROOT 可被测试重定向）。"""
        return history_path(config_mod.ROOT)

    def _latest_history_dir(self) -> str:
        """历史记录里最近一次有成功任务的输出目录；读不到 / 没有返回空串（告警只记 WARN）。"""
        try:
            entries = load_history(
                self._history_path(), warn=lambda msg: self._log("WARN", msg)
            )
            return latest_success_dir(entries)
        except Exception:  # noqa: BLE001
            return ""

    def _record_history(self, jobs) -> None:
        """任务结束（成功/失败/取消）时写一条历史。任何异常只记 WARN，不影响收尾。"""
        try:
            jobs = list(jobs or [])
            target = ""
            for job in jobs:
                target = str(getattr(job, "target", "") or "").strip()
                if target:
                    break
            if not target:
                target = str(self._target or "").strip()
            try:
                out_dir = self.out_dir_var.get().strip()
            except Exception:  # noqa: BLE001
                out_dir = ""
            entry = build_history_entry(
                jobs,
                target=target,
                target_label=self._target_label(target) if target else "",
                fallback_dirs=[self._last_opened_dir, out_dir],
            )
            append_history(self._history_path(), entry)
        except Exception as exc:  # noqa: BLE001
            try:
                self._log("WARN", f"写入历史记录失败：{exc}")
            except Exception:  # noqa: BLE001
                pass

    def _open_history(self) -> None:
        """打开历史记录窗口；已打开则刷新并置前，关闭后再打开会重新读取文件。"""
        try:
            from ui.history_dialog import HistoryDialog

            dlg = self._get_live_dialog("_history_dialog")
            if dlg is not None:
                try:
                    dlg.deiconify()
                    dlg.lift()
                    dlg.focus_set()
                    dlg.refresh()
                except Exception:  # noqa: BLE001
                    pass
                return
            self._history_dialog = HistoryDialog(self, log_cb=self._log)
            self._history_dialog.lift()
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开历史记录", f"打开历史记录失败：\n{exc}", parent=self)

    def _open_output_folder(self) -> None:
        folder = ""
        if self._last_opened_dir:
            folder = self._last_opened_dir
        elif self.out_dir_var.get().strip():
            folder = self.out_dir_var.get().strip()
        else:
            jobs = list(self.queue_model)
            if jobs:
                try:
                    folder = str(Path(jobs[0].src).parent)
                except Exception:
                    folder = ""
        if not folder:
            # 本次还没成功跑过、输出目录也空：回退到历史里最近一次成功任务的输出目录
            folder = self._latest_history_dir()
        if not folder:
            messagebox.showinfo(
                "打开输出文件夹",
                "还没有可打开的输出文件夹。\n请先添加文件并完成一次转换，或设置输出目录。",
                parent=self,
            )
            return
        if not os.path.isdir(folder):
            messagebox.showwarning(
                "文件夹不存在",
                f"输出文件夹不存在：\n{folder}\n\n请先完成一次转换，或检查输出目录设置。",
                parent=self,
            )
            return
        try:
            os.startfile(folder)  # type: ignore[attr-defined]
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开", f"无法打开输出文件夹：\n{folder}\n{exc}", parent=self)
            return
        self._set_status(f"已打开输出文件夹：{folder}")

    def _launch_tool(self, name: str, path: str) -> bool:
        try:
            os.startfile(path)  # type: ignore[attr-defined]
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                f"无法启动 {name}",
                f"无法启动 {name}：\n{path}\n{exc}\n\n可在「设置」中检查程序路径。",
                parent=self,
            )
            return False
        self._log("INFO", f"已启动 {name}：{path}")
        self._set_status(f"已启动 {name}")
        return True

    def _pdf24_candidates(self, cfg: dict) -> list[str]:
        cands: list[str] = []
        override = _clean_path(cfg.get("pdf24_path"))
        if override:
            cands.append(override)
        for env_key in ("ProgramFiles", "ProgramFiles(x86)"):
            base = os.environ.get(env_key, "")
            if base:
                cands.append(os.path.join(base, "PDF24", "pdf24.exe"))
        local = os.environ.get("LOCALAPPDATA", "")
        if local:
            cands.append(os.path.join(local, "Programs", "PDF24", "pdf24.exe"))
        # 安装目录里的其它 pdf24*.exe 作为备用
        for env_key in ("ProgramFiles", "ProgramFiles(x86)"):
            base = os.environ.get(env_key, "")
            if not base:
                continue
            folder = os.path.join(base, "PDF24")
            try:
                if os.path.isdir(folder):
                    for name in sorted(os.listdir(folder)):
                        low = name.lower()
                        if low.startswith("pdf24") and low.endswith(".exe"):
                            cands.append(os.path.join(folder, name))
            except OSError:
                pass
        # 开始菜单快捷方式（.lnk 可直接 os.startfile）
        cands.extend(_start_menu_candidates(["PDF24*.lnk", "PDF24/*.lnk", "PDF24/*/*.lnk"]))
        return cands

    def _umi_candidates(self, cfg: dict) -> list[str]:
        cands: list[str] = []
        override = _clean_path(cfg.get("umi_ocr_path"))
        if override:
            cands.append(override)
        root = config_mod.ROOT
        for rel in (
            ("tools", "Umi-OCR", "Umi-OCR.exe"),
            ("tools", "Umi-OCR_Rapid", "Umi-OCR.exe"),
            ("Umi-OCR", "Umi-OCR.exe"),
            ("Umi-OCR_Rapid", "Umi-OCR.exe"),
        ):
            cands.append(str(root.joinpath(*rel)))
        try:
            tools_dir = root / "tools"
            if tools_dir.is_dir():
                for path in sorted(tools_dir.glob("Umi-OCR*/Umi-OCR.exe")):
                    cands.append(str(path))
        except OSError:
            pass
        cands.extend(_start_menu_candidates(["Umi-OCR*.lnk", "Umi-OCR*/*.lnk", "Umi-OCR*/*/*.lnk"]))
        return cands

    def _open_pdf24(self) -> None:
        try:
            cfg = config_mod.load()
        except Exception:
            cfg = {}
        path = _first_existing(self._pdf24_candidates(cfg))
        if not path:
            messagebox.showwarning(
                "未找到 PDF24",
                "未找到 PDF24。\n请重新安装 PDF24，或在「设置」中指定 PDF24 的可执行文件路径。",
                parent=self,
            )
            return
        self._launch_tool("PDF24", path)

    def _open_umi(self) -> None:
        try:
            cfg = config_mod.load()
        except Exception:
            cfg = {}
        path = _first_existing(self._umi_candidates(cfg))
        if not path:
            messagebox.showwarning(
                "未找到 Umi-OCR",
                "未找到 Umi-OCR。\n请重新安装 Umi-OCR，或在「设置」中指定 Umi-OCR 的可执行文件路径。",
                parent=self,
            )
            return
        self._launch_tool("Umi-OCR", path)

    # ==================================================================
    # 日志按钮
    # ==================================================================
    def _copy_log(self) -> None:
        try:
            text = self.log_text.get("1.0", "end-1c")
            self.clipboard_clear()
            self.clipboard_append(text)
            self.update_idletasks()
        except tk.TclError as exc:
            messagebox.showerror("复制失败", f"无法复制日志：{exc}", parent=self)
            return
        self._set_status(f"已复制日志到剪贴板（{len(text)} 字符）")

    def _export_log(self) -> None:
        try:
            text = self.log_text.get("1.0", "end-1c")
            initial = f"格式转换日志_{time.strftime('%Y%m%d_%H%M%S')}.txt"
            kwargs = {"parent": self, "title": "导出日志", "defaultextension": ".txt",
                      "initialfile": initial, "filetypes": [("文本文件", "*.txt"), ("所有文件", "*.*")]}
            folder = self._initial_dir()
            if folder:
                kwargs["initialdir"] = folder
            path = filedialog.asksaveasfilename(**kwargs)
        except tk.TclError:
            path = ""
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8", newline="\n") as fh:
                fh.write(text)
                if text and not text.endswith("\n"):
                    fh.write("\n")
        except OSError as exc:
            messagebox.showerror("导出失败", f"无法写入日志文件：\n{path}\n{exc}", parent=self)
            return
        self._log("INFO", f"日志已导出：{path}")
        self._set_status(f"日志已导出：{path}")

    def _clear_log(self) -> None:
        try:
            self.log_text.configure(state="normal")
            self.log_text.delete("1.0", "end")
            self.log_text.configure(state="disabled")
        except tk.TclError:
            return
        self._set_status("日志已清空")

    # ==================================================================
    # 设置 / 自检
    # ==================================================================
    def _open_settings(self) -> None:
        try:
            from ui.settings_dialog import SettingsDialog

            dlg = SettingsDialog(self)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开设置", f"打开设置失败：{exc}", parent=self)
            return
        self.wait_window(dlg)
        if getattr(dlg, "saved", False):
            try:
                self._cfg = config_mod.load()
            except Exception:
                pass
            try:
                registry.invalidate()
            except Exception:
                pass
            self._refresh_targets(refresh=True)
            self._log("INFO", "设置已保存，已重新检测可用的引擎与目标格式。")
            self._set_status("设置已保存")

    def _open_health(self) -> None:
        try:
            from ui.health_dialog import HealthDialog

            dlg = self._health_dialog
            if dlg is not None and dlg.winfo_exists():
                dlg.deiconify()
                dlg.lift()
                dlg.focus_set()
                try:
                    dlg.refresh_engines()
                except Exception:
                    pass
                return
            self._health_dialog = HealthDialog(self)
            self._health_dialog.lift()
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开自检", f"打开引擎自检失败：{exc}", parent=self)

    # ==================================================================
    # v1.1 新入口：PDF 工具 / YouTube→MD（懒加载工厂，保留对话框引用）
    # ==================================================================
    def _get_live_dialog(self, attr: str):
        """取仍然存活的对话框对象；已销毁/未创建返回 None。"""
        dlg = getattr(self, attr, None)
        if dlg is None:
            return None
        try:
            exists_fn = getattr(dlg, "winfo_exists", None)
            if callable(exists_fn):
                if exists_fn():
                    return dlg
                setattr(self, attr, None)
                return None
            return dlg
        except Exception:
            setattr(self, attr, None)
            return None

    def _raise_dialog(
        self,
        dlg,
        refresh_names=(
            "refresh",
            "refresh_files",
            "reload",
            "reload_files",
            "_refresh_default_output",
            "refresh_default_output",
            "refresh_network_allowed",
            "_refresh_network_allowed",
        ),
    ) -> None:
        """把已打开的对话框前置并尽量刷新内容（不重复创建）。"""
        for action in ("deiconify", "lift", "focus_set"):
            fn = getattr(dlg, action, None)
            if callable(fn):
                try:
                    fn()
                except Exception:
                    pass
        for name in refresh_names:
            fn = getattr(dlg, name, None)
            if callable(fn):
                try:
                    fn()
                    break
                except Exception:
                    continue

    def _open_pdf_tools(self) -> None:
        if self._busy or self._runner.is_busy():
            messagebox.showinfo("正在转换中", "正在转换中，稍后再打开 PDF 工具", parent=self)
            return
        dlg = self._get_live_dialog("_pdf_tools_dialog")
        if dlg is not None:
            self._raise_dialog(dlg)
            return
        try:
            from ui.pdf_tools_dialog import open_pdf_tools_dialog
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                "无法打开 PDF 工具",
                f"PDF 工具对话框模块缺失或无法加载：\n{exc}\n\n请确认程序文件完整。",
                parent=self,
            )
            return
        try:
            dlg = open_pdf_tools_dialog(self, log_cb=self._log, default_dir=self._initial_dir())
        except Exception as exc:  # noqa: BLE001
            self._log("ERROR", f"打开 PDF 工具失败：{exc}\n{traceback.format_exc(limit=4)}")
            messagebox.showerror("无法打开 PDF 工具", f"打开 PDF 工具失败：\n{exc}", parent=self)
            return
        self._pdf_tools_dialog = dlg
        if dlg is not None:
            lift = getattr(dlg, "lift", None)
            if callable(lift):
                try:
                    lift()
                except Exception:
                    pass

    def _open_youtube(self) -> None:
        dlg = self._get_live_dialog("_youtube_dialog")
        if dlg is not None:
            self._raise_dialog(dlg)
            return
        try:
            from ui.youtube_dialog import open_youtube_dialog
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                "无法打开 YouTube→MD",
                f"YouTube→MD 对话框模块缺失或无法加载：\n{exc}\n\n请确认程序文件完整。",
                parent=self,
            )
            return
        try:
            dlg = open_youtube_dialog(self, log_cb=self._log)
        except Exception as exc:  # noqa: BLE001
            self._log("ERROR", f"打开 YouTube→MD 失败：{exc}\n{traceback.format_exc(limit=4)}")
            messagebox.showerror("无法打开 YouTube→MD", f"打开 YouTube→MD 失败：\n{exc}", parent=self)
            return
        self._youtube_dialog = dlg
        if dlg is not None:
            lift = getattr(dlg, "lift", None)
            if callable(lift):
                try:
                    lift()
                except Exception:
                    pass

    def _open_webmd(self) -> None:
        """网页 / GitHub → Markdown（v1.2）：懒加载工厂，保留引用，再次点击前置。"""
        dlg = self._get_live_dialog("_webmd_dialog")
        if dlg is not None:
            self._raise_dialog(dlg)
            return
        try:
            from ui.webmd_dialog import open_webmd_dialog
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                "无法打开 网页→MD",
                f"网页→MD 对话框模块缺失或无法加载：\n{exc}\n\n请确认程序文件完整。",
                parent=self,
            )
            return
        try:
            dlg = open_webmd_dialog(self, log_cb=self._log)
        except Exception as exc:  # noqa: BLE001
            self._log("ERROR", f"打开 网页/GitHub→MD 失败：{exc}\n{traceback.format_exc(limit=4)}")
            messagebox.showerror("无法打开 网页→MD", f"打开 网页→MD 失败：\n{exc}", parent=self)
            return
        self._webmd_dialog = dlg
        if dlg is not None:
            lift = getattr(dlg, "lift", None)
            if callable(lift):
                try:
                    lift()
                except Exception:
                    pass

    # ==================================================================
    # 关闭
    # ==================================================================
    def _cancel_after(self) -> None:
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None

    def _on_close(self) -> None:
        if self._runner.is_busy():
            try:
                if not messagebox.askyesno("退出", "有任务正在运行，确定取消并退出？", parent=self):
                    return
            except tk.TclError:
                pass
            try:
                self._runner.cancel()
            except Exception:
                pass
            self._log("WARN", "正在取消当前任务并退出…")
            self._closing = True
            self._cancel_after()
            try:
                self.update_idletasks()
            except Exception:
                pass
            self._runner.join(5)
        else:
            self._closing = True
            self._cancel_after()

        # 一并关闭自检窗口（其后台线程为 daemon，不会阻止退出）
        try:
            if self._health_dialog is not None and self._health_dialog.winfo_exists():
                self._health_dialog.destroy()
        except Exception:
            pass

        # 关闭窗口时保存未完成任务（空队列/全成功会删除 state 文件）
        self._save_queue_state()

        try:
            geom = self.geometry()
        except Exception:
            geom = ""
        last_dir = self.out_dir_var.get().strip() or self._last_opened_dir or ""
        if not last_dir:
            # 两个来源都为空时不要用空串覆盖已有值：先回退到历史最近一次成功输出目录，
            # 再退回当前 config 里已有的 last_output_dir（保留原值）。
            last_dir = self._latest_history_dir()
        if not last_dir:
            try:
                last_dir = str(config_mod.load().get("last_output_dir") or "").strip()
            except Exception:  # noqa: BLE001
                last_dir = str((self._cfg or {}).get("last_output_dir") or "").strip()
        try:
            config_mod.update(window_geometry=geom, last_output_dir=last_dir)
        except Exception as exc:  # noqa: BLE001
            try:
                logging_setup.write("WARN", f"保存配置失败：{exc}")
            except Exception:
                pass
        try:
            self.destroy()
        except Exception:
            pass
