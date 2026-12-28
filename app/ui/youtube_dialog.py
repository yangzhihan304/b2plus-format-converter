"""YouTube → Markdown 对话框（v1.1，非模态 Toplevel）。

- 打开时读 config.load()：network_allowed 不为 True → 中文提示并禁用「开始」，不联网、不自动改设置；
- 联网状态开启时也必须在每次动作前勾选「我确认本次联网访问 YouTube」，才开始后台任务；
- 后台线程只调用 core.youtube.youtube_to_markdown 并把结果放进 queue，
  界面通过 after 轮询刷新，后台线程绝不触碰 Tk；
- 只有用户显式点击「开始」才联网；关闭窗口 / 取消会置位 cancel_event 终止子进程。
- log_cb：可选回调；默认以 ``log_cb(line)`` 调用，若为 ``(level, msg)`` 两参数形式
  （如主窗口 ``self._log``）则自动改用 ``log_cb("INFO", line)``。
"""
from __future__ import annotations

import os
import queue
import threading
import time
import tkinter as tk
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from core import config as config_mod
from core import youtube as youtube_mod

NETWORK_DISABLED_TEXT = (
    "联网功能已关闭：请到 设置 → 隐私 勾选『允许联网（仅 YouTube 下载字幕/音频）』后再使用"
)
ONLINE_NOTICE_TEXT = (
    "本操作会联网访问 YouTube（仅下载该视频的字幕；无字幕时下载音频并在本机离线转写，不上传其它内容）"
)
CONFIRM_TEXT = "我确认本次联网访问 YouTube"


class YouTubeDialog(tk.Toplevel):
    POLL_MS = 120

    def __init__(self, parent, log_cb=None):
        super().__init__(parent)
        self.title("YouTube → Markdown")
        try:
            self.transient(parent)
        except tk.TclError:
            pass
        self._parent = parent
        self._log_cb = log_cb
        self._q: "queue.Queue[tuple[str, object]]" = queue.Queue()
        self._running = False
        self._closed = False
        self._after_id: str | None = None
        self._cancel_event = threading.Event()
        self._worker: threading.Thread | None = None
        self._result_path: str | None = None

        try:
            cfg = config_mod.load()
        except Exception:  # noqa: BLE001
            cfg = dict(config_mod.DEFAULTS)
        self._network_enabled = cfg.get("network_allowed") is True
        last_dir = str(cfg.get("last_output_dir") or "").strip()
        self._default_dir = last_dir if last_dir else str(Path.home() / "Documents")
        try:
            self._timeout = float(cfg.get("timeout_seconds") or 600)
        except (TypeError, ValueError):
            self._timeout = 600.0
        if self._timeout <= 0:
            self._timeout = 600.0

        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind("<Escape>", lambda _e: self._on_close())
        self.bind("<FocusIn>", self._on_focus_in)
        self.update_idletasks()
        self._center_on_parent()
        self._apply_network_state()
        self._refresh_buttons()
        try:
            self.lift()
            self.focus_set()
        except tk.TclError:
            pass
        if not self._network_enabled:
            # 立即提示；仍保留并显示对话框（输入控件可选，仅「开始」不可用）
            try:
                messagebox.showinfo("联网功能已关闭", NETWORK_DISABLED_TEXT, parent=self)
            except tk.TclError:
                pass

    # ------------------------------------------------------------------
    # 界面构建
    # ------------------------------------------------------------------
    def _build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        outer = ttk.Frame(self, padding=12)
        outer.grid(row=0, column=0, sticky="nsew")
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(6, weight=1)

        # 0) 醒目提示条
        self.notice_label = tk.Label(
            outer,
            text=ONLINE_NOTICE_TEXT,
            bg="#FEF3C7",
            fg="#92400E",
            justify="left",
            anchor="w",
            wraplength=690,
            padx=10,
            pady=8,
            relief="solid",
            borderwidth=1,
        )
        self.notice_label.grid(row=0, column=0, sticky="ew")

        # 1) 链接
        link_frame = ttk.Frame(outer)
        link_frame.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        link_frame.columnconfigure(1, weight=1)
        ttk.Label(link_frame, text="YouTube 链接：").grid(row=0, column=0, sticky="w")
        self.url_var = tk.StringVar(master=self, value="")
        self.url_entry = ttk.Entry(link_frame, textvariable=self.url_var)
        self.url_entry.grid(row=0, column=1, sticky="ew", padx=(6, 0))
        ttk.Label(
            link_frame,
            text="支持粘贴 watch?v=… / youtu.be/… / shorts/… / live/… 链接，或 11 位视频 ID",
            foreground="#6B7280",
        ).grid(row=1, column=1, sticky="w", padx=(6, 0), pady=(3, 0))
        self.url_entry.bind("<Return>", self._on_return)

        # 2) 输出目录
        dir_frame = ttk.Frame(outer)
        dir_frame.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        dir_frame.columnconfigure(1, weight=1)
        ttk.Label(dir_frame, text="输出目录：").grid(row=0, column=0, sticky="w")
        self.dir_var = tk.StringVar(master=self, value=self._default_dir)
        self.dir_entry = ttk.Entry(dir_frame, textvariable=self.dir_var)
        self.dir_entry.grid(row=0, column=1, sticky="ew", padx=(6, 0))
        self.btn_browse = ttk.Button(dir_frame, text="浏览…", width=8, command=self._browse_dir)
        self.btn_browse.grid(row=0, column=2, sticky="w", padx=(6, 0))

        # 3) 每次动作的显式确认（默认不勾）
        self.confirm_var = tk.BooleanVar(master=self, value=False)
        self.chk_confirm = ttk.Checkbutton(
            outer, text=CONFIRM_TEXT, variable=self.confirm_var, command=self._on_confirm_changed
        )
        self.chk_confirm.grid(row=3, column=0, sticky="w", pady=(12, 0))

        # 4) 操作按钮
        btns = ttk.Frame(outer)
        btns.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        btns.columnconfigure(3, weight=1)
        self.btn_start = ttk.Button(btns, text="开始", width=10, command=self._on_start)
        self.btn_cancel = ttk.Button(btns, text="取消", width=10, command=self._on_cancel)
        self.btn_close = ttk.Button(btns, text="关闭", width=10, command=self._on_close)
        self.btn_start.grid(row=0, column=0, padx=(0, 6))
        self.btn_cancel.grid(row=0, column=1, padx=(0, 6))
        self.btn_close.grid(row=0, column=2)

        # 5) 状态
        self.status_var = tk.StringVar(master=self, value="就绪")
        ttk.Label(outer, textvariable=self.status_var, foreground="#374151", anchor="w").grid(
            row=5, column=0, sticky="ew", pady=(8, 4)
        )

        # 6) 日志（只读）
        log_frame = ttk.LabelFrame(outer, text="日志", padding=6)
        log_frame.grid(row=6, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        self.log_text = tk.Text(
            log_frame,
            height=9,
            state="disabled",
            wrap="word",
            font=("Consolas", 9),
            relief="solid",
            borderwidth=1,
            padx=6,
            pady=4,
            undo=False,
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")
        lsb = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=lsb.set)
        lsb.grid(row=0, column=1, sticky="ns")

        # 7) 结果 + 打开按钮
        result_frame = ttk.Frame(outer)
        result_frame.grid(row=7, column=0, sticky="ew", pady=(8, 0))
        result_frame.columnconfigure(0, weight=1)
        self.result_var = tk.StringVar(master=self, value="尚未生成文件")
        ttk.Label(
            result_frame,
            textvariable=self.result_var,
            foreground="#374151",
            justify="left",
            anchor="w",
            wraplength=690,
        ).grid(row=0, column=0, columnspan=3, sticky="ew")
        self.btn_open_file = ttk.Button(result_frame, text="打开文件", command=self._open_file)
        self.btn_open_dir = ttk.Button(result_frame, text="打开文件夹", command=self._open_folder)
        self.btn_open_file.grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.btn_open_dir.grid(row=1, column=1, sticky="w", padx=(6, 0), pady=(6, 0))

        self._append_log("提示：仅在你勾选确认并点击「开始」后才会联网；本窗口不会修改联网设置。")

    def _center_on_parent(self) -> None:
        try:
            parent = self._parent
            w = max(self.winfo_reqwidth(), 760)
            h = max(self.winfo_reqheight(), 640)
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = max(parent.winfo_width(), 1), max(parent.winfo_height(), 1)
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            x = max(0, min(px + max(0, (pw - w) // 2), max(0, sw - w)))
            y = max(0, min(py + max(0, (ph - h) // 2), max(0, sh - h)))
            self.geometry(f"{w}x{h}+{x}+{y}")
            self.minsize(680, 540)
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    # 状态 / 按钮
    # ------------------------------------------------------------------
    def _apply_network_state(self) -> None:
        try:
            if self._network_enabled:
                self.notice_label.configure(text=ONLINE_NOTICE_TEXT, bg="#FEF3C7", fg="#92400E")
                self.status_var.set("就绪：请填写链接、选择输出目录，并勾选本次联网确认")
            else:
                self.notice_label.configure(text=NETWORK_DISABLED_TEXT, bg="#FEE2E2", fg="#991B1B")
                self.status_var.set("联网功能已关闭：到 设置 → 隐私 勾选允许联网后再使用（当前不可开始）")
        except tk.TclError:
            pass

    def _refresh_buttons(self) -> None:
        try:
            if self._running:
                start_state = "disabled"
                cancel_state = "normal"
                input_state = "disabled"
            else:
                start_state = (
                    "normal" if (self._network_enabled and bool(self.confirm_var.get())) else "disabled"
                )
                cancel_state = "disabled"
                input_state = "normal"
            self.btn_start.configure(state=start_state)
            self.btn_cancel.configure(state=cancel_state)
            self.btn_browse.configure(state=input_state)
            self.url_entry.configure(state=input_state)
            self.dir_entry.configure(state=input_state)
            self.chk_confirm.configure(state="disabled" if self._running else "normal")
            has_result = bool(self._result_path) and os.path.isfile(str(self._result_path))
            self.btn_open_file.configure(state="normal" if (has_result and not self._running) else "disabled")
            self.btn_open_dir.configure(
                state="normal" if (bool(self._result_path) and not self._running) else "disabled"
            )
        except tk.TclError:
            pass

    def _refresh_network_allowed(self) -> None:
        """非模态窗口：用户在别处改了设置后回到本窗口时同步联网开关状态（只读配置，不改设置）。"""
        if self._closed or self._running:
            return
        try:
            cfg = config_mod.load()
        except Exception:  # noqa: BLE001
            return
        allowed = cfg.get("network_allowed") is True
        if allowed != self._network_enabled:
            self._network_enabled = allowed
            self._apply_network_state()
            self._refresh_buttons()

    def _on_focus_in(self, _event=None) -> None:
        self._refresh_network_allowed()

    def _on_confirm_changed(self) -> None:
        self._refresh_network_allowed()
        self._refresh_buttons()

    def _append_log(self, text: str) -> None:
        if self._closed:
            return
        try:
            widget = self.log_text
            widget.configure(state="normal")
            widget.insert("end", str(text) + "\n")
            widget.see("end")
            widget.configure(state="disabled")
        except tk.TclError:
            pass

    def _forward_log_cb(self, line: str) -> None:
        """把一行日志转给调用方。

        兼容两种回调：``log_cb(line)``（单参数）与主窗口的 ``_log(level, msg)``（两参数）；
        两参数形式失败时以 ``log_cb("INFO", line)`` 重试。
        """
        cb = self._log_cb
        if cb is None:
            return
        text = str(line)
        try:
            cb(text)
        except TypeError:
            try:
                cb("INFO", text)
            except Exception:  # noqa: BLE001
                pass
        except Exception:  # noqa: BLE001
            pass

    # ------------------------------------------------------------------
    # 浏览 / 开始 / 取消 / 关闭
    # ------------------------------------------------------------------
    def _browse_dir(self) -> None:
        if self._closed or self._running:
            return
        current = self.dir_var.get().strip() or self._default_dir
        kwargs: dict = {"parent": self, "title": "选择 Markdown 输出目录"}
        if current and os.path.isdir(current):
            kwargs["initialdir"] = current
        try:
            path = filedialog.askdirectory(**kwargs)
        except tk.TclError:
            path = ""
        if path:
            self.dir_var.set(os.path.normpath(path))

    def _on_return(self, _event=None):
        self._on_start()
        return "break"

    def _on_start(self) -> None:
        if self._closed or self._running:
            return
        # 每次开始前重新读配置：即使打开对话框后联网被关闭，也绝不联网
        try:
            cfg = config_mod.load()
        except Exception:  # noqa: BLE001
            cfg = {}
        if cfg.get("network_allowed") is not True:
            self._network_enabled = False
            self._apply_network_state()
            self._refresh_buttons()
            try:
                messagebox.showinfo("联网功能已关闭", NETWORK_DISABLED_TEXT, parent=self)
            except tk.TclError:
                pass
            return
        if not bool(self.confirm_var.get()):
            try:
                messagebox.showwarning(
                    "需要确认", "请先勾选『我确认本次联网访问 YouTube』后再开始。", parent=self
                )
            except tk.TclError:
                pass
            return
        url = self.url_var.get().strip()
        if not url:
            try:
                messagebox.showwarning(
                    "缺少链接",
                    "请填写 YouTube 链接（watch?v=… / youtu.be/… / shorts/… / live/…）。",
                    parent=self,
                )
            except tk.TclError:
                pass
            return
        try:
            youtube_mod.parse_video_id(url)
        except ValueError as exc:
            try:
                messagebox.showwarning("链接有误", str(exc), parent=self)
            except tk.TclError:
                pass
            return
        out_dir = self.dir_var.get().strip()
        if not out_dir:
            try:
                messagebox.showwarning("缺少输出目录", "请选择或填写输出目录。", parent=self)
            except tk.TclError:
                pass
            return

        # 用户显式确认 + 配置已开启 才允许联网
        self._running = True
        self._cancel_event = threading.Event()
        self._result_path = None
        self.result_var.set("转换中…（联网获取字幕；无字幕时下载音频并在本机离线转写）")
        self.status_var.set("正在处理…")
        self._append_log(f"[{time.strftime('%H:%M:%S')}] 开始：{url} → {out_dir}")
        self._append_log("[联网] 已获得用户本次显式确认（配置 network_allowed=True + 勾选确认）")
        self._forward_log_cb(f"[YouTube] 开始：{url}（用户已在本窗口显式勾选确认联网）")
        self._refresh_buttons()
        try:
            self._worker = threading.Thread(
                target=self._worker_run,
                args=(url, out_dir, self._cancel_event, self._timeout),
                name="fmtconv-youtube",
                daemon=True,
            )
            self._worker.start()
        except Exception as exc:  # noqa: BLE001
            self._running = False
            self.status_var.set("启动后台任务失败")
            self._append_log(f"[失败] 无法启动后台线程：{exc}")
            self._forward_log_cb(f"[YouTube] 失败：无法启动后台线程：{exc}")
            self._refresh_buttons()
            try:
                messagebox.showerror("启动失败", f"无法启动后台任务：\n{exc}", parent=self)
            except tk.TclError:
                pass
            return
        self._schedule_poll()

    def _worker_run(self, url: str, out_dir: str, cancel_event: threading.Event, timeout: float) -> None:
        """后台线程：只调用纯逻辑的 youtube_to_markdown 并把事件放进 queue，不触碰 Tk。"""
        put = self._q.put
        try:
            result = youtube_mod.youtube_to_markdown(
                url,
                out_dir,
                log=lambda msg: put(("log", str(msg))),
                cancel_event=cancel_event,
                network_allowed=True,
                timeout=timeout,
            )
            put(("done", result))
        except youtube_mod.CancelledError:
            put(("cancelled", None))
        except Exception as exc:  # noqa: BLE001
            if cancel_event.is_set():
                put(("cancelled", None))
            else:
                put(("error", str(exc) or type(exc).__name__))

    # ------------------------------------------------------------------
    # queue + after 轮询
    # ------------------------------------------------------------------
    def _schedule_poll(self) -> None:
        if self._closed:
            return
        try:
            self._after_id = self.after(self.POLL_MS, self._poll)
        except tk.TclError:
            self._after_id = None

    def _poll(self) -> None:
        self._after_id = None
        if self._closed:
            return
        finished = False
        try:
            while True:
                try:
                    kind, payload = self._q.get_nowait()
                except queue.Empty:
                    break
                if kind == "log":
                    text = str(payload)
                    self._append_log(text)
                    self._forward_log_cb("[YouTube] " + text)
                elif kind == "done":
                    self._on_done(payload)
                    finished = True
                elif kind == "cancelled":
                    self._on_cancelled()
                    finished = True
                elif kind == "error":
                    self._on_error(str(payload))
                    finished = True
        except Exception:  # noqa: BLE001
            self._append_log("界面刷新异常：\n" + traceback.format_exc(limit=6))
            self._finish_run("界面刷新异常")
            finished = True
        if not finished and self._running:
            self._schedule_poll()

    def _on_done(self, result) -> None:
        if not isinstance(result, dict) or not result.get("path"):
            self._on_error("转换结束但未返回有效的产物路径。")
            return
        path = str(result.get("path"))
        method = str(result.get("method") or "")
        engine = str(result.get("engine") or "")
        title = str(result.get("title") or "")
        chars = result.get("transcript_chars", 0)
        self._result_path = path
        extra = f"{method}（{engine}）" if (method == "本地 ASR" and engine) else method
        self.result_var.set(f"已完成：{title}\n{extra}｜正文 {chars} 字符\n{path}")
        self.status_var.set("完成")
        self._append_log(
            f"[{time.strftime('%H:%M:%S')}] 完成：{path}（{extra}，正文 {chars} 字符）"
        )
        self._forward_log_cb(f"[YouTube] 完成：{path}（{extra}，正文 {chars} 字符）")
        self._finish_run()

    def _on_error(self, message: str) -> None:
        self.status_var.set("失败")
        self.result_var.set("失败，详情见日志与弹窗。")
        self._append_log(f"[失败] {message}")
        self._forward_log_cb(f"[YouTube] 失败：{message}")
        self._finish_run()
        try:
            messagebox.showerror("YouTube → Markdown 失败", message, parent=self)
        except tk.TclError:
            pass

    def _on_cancelled(self) -> None:
        self.status_var.set("已取消")
        self.result_var.set("已取消：未生成 Markdown（临时文件已清理）")
        self._append_log(f"[{time.strftime('%H:%M:%S')}] 已取消")
        self._forward_log_cb("[YouTube] 已取消")
        self._finish_run()

    def _finish_run(self, status_text: str | None = None) -> None:
        self._running = False
        # 本次动作结束（完成/失败/取消）后自动取消勾选：下一次联网动作必须由用户重新显式确认
        try:
            self.confirm_var.set(False)
        except tk.TclError:
            pass
        if status_text:
            try:
                self.status_var.set(status_text)
            except tk.TclError:
                pass
        self._refresh_buttons()

    def _on_cancel(self) -> None:
        if self._closed or not self._running:
            return
        self._cancel_event.set()
        try:
            self.status_var.set("正在取消…（终止子进程并清理临时文件）")
            self.btn_cancel.configure(state="disabled")
        except tk.TclError:
            pass
        self._append_log(f"[{time.strftime('%H:%M:%S')}] 用户请求取消：正在终止当前子进程…")

    def _on_close(self) -> None:
        if self._closed:
            return
        if self._running:
            try:
                ok = messagebox.askyesno(
                    "任务进行中",
                    "YouTube 任务仍在后台运行。\n关闭窗口将取消本次操作（终止子进程并清理临时文件）。\n\n确定关闭吗？",
                    parent=self,
                )
            except tk.TclError:
                ok = True
            if not ok:
                return
            self._cancel_event.set()
        self._closed = True
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except Exception:  # noqa: BLE001
                pass
            self._after_id = None
        try:
            self.grab_release()
        except Exception:  # noqa: BLE001
            pass
        try:
            self.destroy()
        except Exception:  # noqa: BLE001
            pass

    # ------------------------------------------------------------------
    # 打开产物
    # ------------------------------------------------------------------
    def _open_file(self) -> None:
        path = self._result_path
        if not path:
            return
        if not os.path.isfile(path):
            try:
                messagebox.showwarning("文件不存在", f"找不到文件：\n{path}", parent=self)
            except tk.TclError:
                pass
            return
        startfile = getattr(os, "startfile", None)
        if startfile is None:
            self._open_error(path, "当前系统不支持直接打开文件。")
            return
        try:
            startfile(path)
        except OSError as exc:
            self._open_error(path, str(exc))

    def _open_folder(self) -> None:
        path = self._result_path
        if not path:
            return
        folder = os.path.dirname(path)
        if not os.path.isdir(folder):
            try:
                messagebox.showwarning("文件夹不存在", f"找不到文件夹：\n{folder}", parent=self)
            except tk.TclError:
                pass
            return
        startfile = getattr(os, "startfile", None)
        if startfile is None:
            self._open_error(folder, "当前系统不支持直接打开文件夹。")
            return
        try:
            startfile(folder)
        except OSError as exc:
            self._open_error(folder, str(exc))

    def _open_error(self, target: str, detail: str) -> None:
        try:
            messagebox.showerror("打开失败", f"无法打开：\n{target}\n\n{detail}", parent=self)
        except tk.TclError:
            pass


def open_youtube_dialog(master, log_cb=None) -> YouTubeDialog:
    """创建并返回非模态的 YouTube → Markdown 对话框（由调用方持有引用）。"""
    return YouTubeDialog(master, log_cb=log_cb)
