"""设置对话框（模态）：引擎路径覆盖、转换参数、隐私与 Obsidian 库。

- 引擎路径可留空：由各引擎在 PATH / 常见安装位置自动探测
  （OCR Python、yt-dlp、Docling Python、ASR Python/脚本也存 engine_paths）；
- v1.2：「允许联网」仅用于 YouTube→Markdown 与 网页/GitHub→Markdown（默认关闭，
  开启后仍需在各自对话框中再次勾选确认才会联网）；其它功能与 Obsidian 复制全部本地离线；
- v1.3：新增本地 AI 整理（Markdown）——纯本机 Ollama（默认 127.0.0.1:11434 / qwen3-vl:4b-instruct），
  默认可用、不联网、不填 key；云端 AI 服务仍不启用（置灰），不保存任何密钥。Ollama 地址/模型可留空用默认；
- Obsidian 库：仅本地复制 .md，由 runner 在 Markdown 成功后执行，本对话框只保存配置。
"""
from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from core import config as config_mod
from core import logging_setup
from core import registry

# (engine_paths 键, 界面标签)
_ENGINE_FIELDS = [
    ("ffmpeg", "FFmpeg"),
    ("soffice", "LibreOffice（soffice）"),
    ("pandoc", "Pandoc"),
    ("sevenzip", "7-Zip"),
    ("ocr_python", "OCR Python（已装 rapidocr_onnxruntime 的 python.exe，留空自动探测）"),
    ("yt_dlp", "yt-dlp（YouTube→Markdown 用）"),
    ("docling_python", "Docling Python（版面解析环境 .venv-docling 的 python.exe，留空自动探测）"),
    ("asr_python", "ASR Python（本机离线转写环境，如已装 SenseVoice/faster-whisper 的 python.exe）"),
    ("asr_script", "ASR 脚本（asr.py 完整路径）"),
]
# (config 顶层键, 界面标签)
_TOOL_FIELDS = [
    ("pdf24_path", "PDF24"),
    ("umi_ocr_path", "Umi-OCR"),
]


class SettingsDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("设置")
        self.saved = False
        self._parent = parent
        try:
            self._cfg = config_mod.load()
        except Exception:
            self._cfg = dict(config_mod.DEFAULTS)
        self._engine_vars: dict[str, tk.StringVar] = {}
        self._num_vars: dict[str, tk.StringVar] = {}
        self.transient(parent)
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        self.bind("<Escape>", lambda _e: self._on_cancel())
        self.bind("<Return>", self._on_return)
        self.update_idletasks()
        self._center_on_parent()
        try:
            self.grab_set()
        except tk.TclError:
            pass
        try:
            self.focus_set()
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    def _build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        cfg = self._cfg
        engine_paths = cfg.get("engine_paths")
        if not isinstance(engine_paths, dict):
            engine_paths = {}

        # 可滚动正文（引擎路径 / 参数 / 隐私 / Obsidian 库），底部按钮固定可见
        body = ttk.Frame(self)
        body.grid(row=0, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        self._canvas = tk.Canvas(body, highlightthickness=0, borderwidth=0)
        self._canvas_vsb = ttk.Scrollbar(body, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=self._canvas_vsb.set)
        self._canvas.grid(row=0, column=0, sticky="nsew")
        self._canvas_vsb.grid(row=0, column=1, sticky="ns")
        outer = ttk.Frame(self._canvas, padding=(12, 12, 12, 6))
        self._body_frame = outer
        self._canvas_window = self._canvas.create_window((0, 0), window=outer, anchor="nw")
        outer.columnconfigure(0, weight=1)
        outer.bind("<Configure>", self._on_body_configure)
        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self.bind("<MouseWheel>", self._on_mousewheel)

        # ---------- 引擎路径 ----------
        sec = ttk.LabelFrame(outer, text="引擎路径（可留空，自动探测）", padding=10)
        sec.grid(row=0, column=0, sticky="ew")
        sec.columnconfigure(1, weight=1)
        row = 0
        for key, label in _ENGINE_FIELDS:
            var = tk.StringVar(master=self, value=str(engine_paths.get(key) or ""))
            self._engine_vars[key] = var
            self._engine_row(sec, row, label, var, f"选择 {label.split('（')[0]} 的可执行文件")
            row += 1
        for key, label in _TOOL_FIELDS:
            var = tk.StringVar(master=self, value=str(cfg.get(key) or ""))
            self._engine_vars[key] = var
            self._engine_row(sec, row, label, var, f"选择 {label.split('（')[0]} 的可执行文件")
            row += 1
        ttk.Label(
            sec,
            text=("提示：以上路径均可留空，自动探测。FFmpeg / LibreOffice / Pandoc / 7-Zip 先查 PATH 与常见安装位置；"
                  "PDF24、Umi-OCR 查常见安装位置与项目 tools 目录。\n"
                  "OCR 留空时优先使用本机可选 OCR 环境，其次当前 venv（需已安装 rapidocr_onnxruntime）；"
                  "yt-dlp 留空时查 PATH；ASR 需指向本机装有 SenseVoice / faster-whisper 的 Python 与 asr.py（完全离线，绝不云端转写）；"
                  "Docling Python 留空时自动探测项目旁 .venv-docling 或当前解释器。"),
            foreground="#6B7280",
            wraplength=660,
            justify="left",
        ).grid(row=row, column=0, columnspan=3, sticky="w", pady=(6, 0))

        # ---------- 转换参数 ----------
        params = ttk.LabelFrame(outer, text="转换参数", padding=10)
        params.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        params.columnconfigure(2, weight=1)
        num_fields = [
            ("timeout_seconds", "单任务超时（秒）", 1, 604800, 60, "超时按失败处理，并尝试下一个引擎"),
            ("pdf_dpi", "PDF 渲染 DPI", 30, 1200, 10, "PDF → 图片时的分辨率"),
            ("jpeg_quality", "JPEG 质量（1–100）", 1, 100, 1, "图片压缩 / 转 JPG 时的质量"),
        ]
        for i, (key, label, lo, hi, inc, tip) in enumerate(num_fields):
            default_val = config_mod.DEFAULTS.get(key)
            value = cfg.get(key, default_val)
            var = tk.StringVar(master=self, value=str(value))
            self._num_vars[key] = var
            ttk.Label(params, text=label, width=22, anchor="w").grid(
                row=i, column=0, sticky="w", pady=3, padx=(0, 6)
            )
            ttk.Spinbox(params, from_=lo, to=hi, increment=inc, textvariable=var, width=10).grid(
                row=i, column=1, sticky="w", pady=3
            )
            ttk.Label(params, text=tip, foreground="#6B7280").grid(
                row=i, column=2, sticky="w", padx=(10, 0), pady=3
            )

        # ---------- 隐私 ----------
        privacy = ttk.LabelFrame(outer, text="隐私", padding=10)
        privacy.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        privacy.columnconfigure(0, weight=1)
        ttk.Label(
            privacy,
            text="本工具默认离线：所有转换都在本机完成，不上传文件，不保存任何 API 密钥或账号信息。",
            wraplength=660,
            justify="left",
        ).grid(row=0, column=0, sticky="w")
        self.network_var = tk.BooleanVar(master=self, value=bool(cfg.get("network_allowed", False)))
        ttk.Checkbutton(
            privacy,
            text="允许联网（仅 YouTube→Markdown 与 网页/GitHub→Markdown 使用；默认关闭）",
            variable=self.network_var,
        ).grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Label(
            privacy,
            text=("开启后仍需在各自对话框（YouTube→MD / 网页→MD）中再次勾选确认才会联网。"
                  "其它功能与 Obsidian 复制均本地离线；本地 AI 整理只使用本机 Ollama、不联网，云端 AI 仍未启用；"
                  "「一键自检」也只使用本地临时样本。"),
            foreground="#8A4B08",
            wraplength=660,
            justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(4, 0))

        ai_frame = ttk.LabelFrame(privacy, text="AI 服务（本地 AI 整理默认启用，纯本机）", padding=8)
        ai_frame.grid(row=3, column=0, sticky="ew", pady=(6, 0))
        ai_frame.columnconfigure(1, weight=1)
        self.ai_var = tk.BooleanVar(master=self, value=False)
        ttk.Checkbutton(
            ai_frame, text="启用云端 AI 服务（未启用）", variable=self.ai_var, state="disabled"
        ).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(
            ai_frame,
            text=("本地 AI 整理（Markdown）默认可用：图片/截图、扫描 PDF 先用 RapidOCR / PyMuPDF 取基础文本，"
                  "再由本机 Ollama 的 qwen3-vl:4b-instruct 核验并整理为结构化 Markdown；纯本机 127.0.0.1，"
                  "不联网、不填 key。云端 AI 服务仍不启用，仅预留接口位；不会保存任何密钥。"),
            foreground="#065F46",
            wraplength=660,
            justify="left",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 0))
        ttk.Label(
            ai_frame, text="Ollama 地址（留空用默认 http://127.0.0.1:11434）", width=46, anchor="w"
        ).grid(row=2, column=0, sticky="w", pady=(6, 0))
        self.ollama_url_var = tk.StringVar(
            master=self, value=str(self._cfg.get("ollama_url") or "")
        )
        ttk.Entry(ai_frame, textvariable=self.ollama_url_var, width=36).grid(
            row=2, column=1, sticky="ew", pady=(6, 0)
        )
        ttk.Label(
            ai_frame, text="模型（留空用默认 qwen3-vl:4b-instruct）", width=46, anchor="w"
        ).grid(row=3, column=0, sticky="w", pady=(3, 0))
        self.ollama_model_var = tk.StringVar(
            master=self, value=str(self._cfg.get("ollama_model") or "")
        )
        ttk.Entry(ai_frame, textvariable=self.ollama_model_var, width=36).grid(
            row=3, column=1, sticky="ew", pady=(3, 0)
        )

        # ---------- Obsidian 库（v1.1） ----------
        obsidian = ttk.LabelFrame(outer, text="Obsidian 库", padding=10)
        obsidian.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        obsidian.columnconfigure(1, weight=1)

        self.obsidian_enabled_var = tk.BooleanVar(
            master=self, value=bool(cfg.get("obsidian_enabled", False))
        )
        ttk.Checkbutton(
            obsidian,
            text="Markdown 完成后复制到 Obsidian 库",
            variable=self.obsidian_enabled_var,
        ).grid(row=0, column=0, columnspan=3, sticky="w")

        self.obsidian_vault_var = tk.StringVar(
            master=self, value=str(cfg.get("obsidian_vault_dir") or "")
        )
        ttk.Label(obsidian, text="库根目录", width=22, anchor="w").grid(
            row=1, column=0, sticky="w", pady=3, padx=(0, 6)
        )
        vault_row = ttk.Frame(obsidian)
        vault_row.grid(row=1, column=1, columnspan=2, sticky="ew", pady=3)
        vault_row.columnconfigure(0, weight=1)
        self.obsidian_vault_entry = ttk.Entry(vault_row, textvariable=self.obsidian_vault_var)
        self.obsidian_vault_entry.grid(row=0, column=0, sticky="ew")
        self._btn_browse_vault = ttk.Button(
            vault_row, text="浏览…", width=8, command=self._browse_vault_dir
        )
        self._btn_browse_vault.grid(row=0, column=1, padx=(6, 0))

        sub_default = config_mod.DEFAULTS.get("obsidian_subdir", "格式转换")
        sub_value = cfg.get("obsidian_subdir", sub_default)
        if sub_value is None:
            sub_value = sub_default
        self.obsidian_subdir_var = tk.StringVar(master=self, value=str(sub_value))
        ttk.Label(obsidian, text="库内子目录", width=22, anchor="w").grid(
            row=2, column=0, sticky="w", pady=3, padx=(0, 6)
        )
        ttk.Entry(obsidian, textvariable=self.obsidian_subdir_var, width=30).grid(
            row=2, column=1, columnspan=2, sticky="ew", pady=3
        )

        ttk.Label(
            obsidian,
            text=("仅本地复制 .md，不联网；库目录为空或不存在时只跳过复制并写日志（不影响转换结果）。"
                  "重名文件自动加序号，不覆盖库内已有笔记；关闭本开关即不复制。"),
            foreground="#6B7280",
            wraplength=660,
            justify="left",
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 0))

        # ---------- 按钮（固定底栏，不随正文滚动） ----------
        footer = ttk.Frame(self, padding=(12, 6, 12, 12))
        footer.grid(row=1, column=0, sticky="ew")
        footer.columnconfigure(0, weight=1)
        self._footer = footer
        ttk.Button(footer, text="保存", width=10, command=self._on_save).grid(
            row=0, column=1, padx=(0, 6)
        )
        ttk.Button(footer, text="取消", width=10, command=self._on_cancel).grid(row=0, column=2)

    def _on_body_configure(self, _event=None) -> None:
        try:
            self._canvas.configure(scrollregion=self._canvas.bbox("all"))
        except tk.TclError:
            pass

    def _on_canvas_configure(self, event) -> None:
        try:
            self._canvas.itemconfigure(self._canvas_window, width=event.width)
        except tk.TclError:
            pass

    def _on_mousewheel(self, event) -> None:
        try:
            delta = int(getattr(event, "delta", 0) or 0)
            if delta:
                self._canvas.yview_scroll(int(-delta / 120), "units")
        except (tk.TclError, ValueError):
            pass

    def _engine_row(self, parent, row: int, label: str, var: tk.StringVar, title: str) -> None:
        # 带示例路径的较长标签自动换行，避免被固定列宽裁掉
        if len(label) > 24:
            try:
                wrap = int(230 * max(1.0, self.winfo_fpixels("1i") / 96.0))
            except tk.TclError:
                wrap = 300
            lbl = ttk.Label(parent, text=label, anchor="w", justify="left", wraplength=wrap)
        else:
            lbl = ttk.Label(parent, text=label, width=22, anchor="w")
        lbl.grid(row=row, column=0, sticky="w", pady=3, padx=(0, 6))
        ttk.Entry(parent, textvariable=var, width=46).grid(row=row, column=1, sticky="ew", pady=3)
        ttk.Button(
            parent, text="浏览…", width=8, command=lambda v=var, t=title: self._browse_exe(v, t)
        ).grid(row=row, column=2, sticky="w", padx=(6, 0), pady=3)

    def _browse_vault_dir(self) -> None:
        kwargs: dict = {"parent": self, "title": "选择 Obsidian 库根目录", "mustexist": False}
        current = self.obsidian_vault_var.get().strip().strip('"')
        if current and os.path.isdir(current):
            kwargs["initialdir"] = current
        try:
            folder = filedialog.askdirectory(**kwargs)
        except tk.TclError:
            folder = ""
        if folder:
            self.obsidian_vault_var.set(os.path.normpath(folder))

    def _center_on_parent(self) -> None:
        try:
            parent = self._parent
            self.update_idletasks()
            content_h = self._body_frame.winfo_reqheight() + self._footer.winfo_reqheight() + 14
            content_w = max(self._body_frame.winfo_reqwidth(), self._footer.winfo_reqwidth()) + 26
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            max_h = max(480, int(sh * 0.88))
            w = min(max(content_w, 760), max(720, sw - 40))
            h = max(480, min(content_h, max_h))
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = max(parent.winfo_width(), 1), max(parent.winfo_height(), 1)
            x = px + max(0, (pw - w) // 2)
            y = py + max(0, (ph - h) // 2)
            x = max(0, min(x, max(0, sw - w)))
            y = max(0, min(y, max(0, sh - h)))
            self.geometry(f"{w}x{h}+{x}+{y}")
            self.minsize(min(w, 720), min(h, 480))
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    def _browse_exe(self, var: tk.StringVar, title: str) -> None:
        current = var.get().strip().strip('"')
        folder = os.path.dirname(current) if current else ""
        kwargs: dict = {
            "parent": self,
            "title": title,
            "filetypes": [("可执行文件", "*.exe *.bat *.cmd"), ("所有文件", "*.*")],
        }
        if folder and os.path.isdir(folder):
            kwargs["initialdir"] = folder
        try:
            path = filedialog.askopenfilename(**kwargs)
        except tk.TclError:
            path = ""
        if path:
            var.set(os.path.normpath(path))

    def _on_return(self, _event=None):
        self._on_save()
        return "break"

    def _on_save(self) -> None:
        try:
            timeout = int(str(self._num_vars["timeout_seconds"].get()).strip())
            dpi = int(str(self._num_vars["pdf_dpi"].get()).strip())
            quality = int(str(self._num_vars["jpeg_quality"].get()).strip())
        except (TypeError, ValueError):
            messagebox.showwarning(
                "输入有误", "超时秒数、PDF 渲染 DPI、JPEG 质量都必须是整数。", parent=self
            )
            return
        if not (1 <= timeout <= 604800):
            messagebox.showwarning("输入有误", "超时秒数需在 1–604800 之间（默认 1800）。", parent=self)
            return
        if not (30 <= dpi <= 1200):
            messagebox.showwarning("输入有误", "PDF 渲染 DPI 需在 30–1200 之间（默认 150）。", parent=self)
            return
        if not (1 <= quality <= 100):
            messagebox.showwarning("输入有误", "JPEG 质量需在 1–100 之间（默认 85）。", parent=self)
            return

        engine_paths = self._cfg.get("engine_paths")
        engine_paths = dict(engine_paths) if isinstance(engine_paths, dict) else {}
        for key, _label in _ENGINE_FIELDS:
            engine_paths[key] = self._engine_vars[key].get().strip().strip('"')

        try:
            config_mod.update(
                engine_paths=engine_paths,
                pdf24_path=self._engine_vars["pdf24_path"].get().strip().strip('"'),
                umi_ocr_path=self._engine_vars["umi_ocr_path"].get().strip().strip('"'),
                timeout_seconds=timeout,
                pdf_dpi=dpi,
                jpeg_quality=quality,
                # v1.2：联网开关可勾选（仅 YouTube→Markdown 与 网页/GitHub→Markdown 使用）；
                # 云端 AI 服务始终关闭；本地 AI 整理（Markdown）默认可用，不走 ai_enabled
                network_allowed=bool(self.network_var.get()),
                ai_enabled=False,
                ollama_url=self.ollama_url_var.get().strip().rstrip("/"),
                ollama_model=self.ollama_model_var.get().strip(),
                # v1.1：Obsidian 库（只影响 Markdown 完成后的本地额外复制；由 runner 执行）
                obsidian_enabled=bool(self.obsidian_enabled_var.get()),
                obsidian_vault_dir=self.obsidian_vault_var.get().strip().strip('"'),
                obsidian_subdir=self.obsidian_subdir_var.get().strip(),
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("保存失败", f"保存设置失败：\n{exc}", parent=self)
            return
        try:
            registry.invalidate()
        except Exception:
            pass
        try:
            logging_setup.write("INFO", "设置已保存（引擎路径 / 转换参数 / 隐私 / 本地 AI 整理 / Obsidian 库）")
        except Exception:
            pass
        self.saved = True
        self._release_grab()
        self.destroy()

    def _on_cancel(self) -> None:
        self.saved = False
        self._release_grab()
        self.destroy()

    def _release_grab(self) -> None:
        try:
            self.grab_release()
        except Exception:
            pass
