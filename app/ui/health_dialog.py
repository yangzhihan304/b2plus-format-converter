"""引擎自检与状态窗口。

- 引擎状态表：registry.engines_info(refresh=True)
- 一键自检：后台线程调用 core.selftest.run_selftest(log=...)，只用 queue.Queue +
  UI 线程 after 轮询回传结果，后台线程绝不触碰 Tk。
- 自检不联网、只用临时小样本，后台结束后由 selftest 自行清理。
"""
from __future__ import annotations

import queue
import threading
import time
import tkinter as tk
import traceback
from tkinter import messagebox, ttk

from core import registry


class HealthDialog(tk.Toplevel):
    POLL_MS = 150

    def __init__(self, parent):
        super().__init__(parent)
        self.title("引擎自检与状态")
        self.transient(parent)
        self.geometry("880x640")
        self.minsize(720, 520)
        self._parent = parent
        self._q: "queue.Queue[tuple[str, object]]" = queue.Queue()
        self._running = False
        self._closed = False
        self._after_id: str | None = None
        self._results = None
        self._engine_rows: list[dict] = []
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind("<Escape>", lambda _e: self._on_close())
        self.update_idletasks()
        self._center_on_parent()
        self.refresh_engines()
        try:
            self.lift()
            self.focus_set()
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    def _build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        outer = ttk.Frame(self, padding=10)
        outer.grid(row=0, column=0, sticky="nsew")
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)
        outer.rowconfigure(3, weight=2)

        intro = (
            "下表列出已注册引擎的当前可用性（本地探测）。\n"
            "「一键自检」用临时小样本做快速冒烟测试：不联网、不写用户目录，结束后自动清理临时文件。\n"
            "v1.3 提供 OCR 识别 / 版面还原 / PDF 工具 / 网页·GitHub→MD / YouTube→Markdown / 本地 AI 整理（Markdown）；联网默认关闭，联网前需在对应对话框再次确认。"
        )
        ttk.Label(outer, text=intro, justify="left", wraplength=800).grid(
            row=0, column=0, sticky="w", pady=(0, 6)
        )

        # ---------- 引擎状态表 ----------
        table_frame = ttk.Frame(outer)
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)
        self.engine_tree = ttk.Treeview(
            table_frame,
            columns=("name", "id", "status", "version", "caps"),
            show="headings",
            height=8,
        )
        headings = {"name": "名称", "id": "ID", "status": "状态", "version": "版本 / 原因", "caps": "能力数"}
        widths = {"name": 170, "id": 130, "status": 80, "version": 340, "caps": 70}
        anchors = {"name": "w", "id": "w", "status": "center", "version": "w", "caps": "center"}
        for col in ("name", "id", "status", "version", "caps"):
            self.engine_tree.heading(col, text=headings[col])
            self.engine_tree.column(
                col,
                width=widths[col],
                minwidth=60,
                anchor=anchors[col],
                stretch=(col == "version"),
            )
        self.engine_tree.tag_configure("bad", foreground="#B91C1C")
        self.engine_tree.grid(row=0, column=0, sticky="nsew")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.engine_tree.yview)
        self.engine_tree.configure(yscrollcommand=vsb.set)
        vsb.grid(row=0, column=1, sticky="ns")

        self.status_var = tk.StringVar(master=self, value="")
        ttk.Label(outer, textvariable=self.status_var, foreground="#374151", anchor="w").grid(
            row=2, column=0, sticky="ew", pady=(4, 4)
        )

        # ---------- 自检详情 ----------
        result_frame = ttk.LabelFrame(outer, text="自检详情", padding=6)
        result_frame.grid(row=3, column=0, sticky="nsew")
        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)
        self.detail_text = tk.Text(
            result_frame,
            height=14,
            state="disabled",
            wrap="word",
            font=("Consolas", 9),
            relief="solid",
            borderwidth=1,
            padx=6,
            pady=4,
            undo=False,
        )
        self.detail_text.tag_configure("ok", foreground="#15803D")
        self.detail_text.tag_configure("fail", foreground="#B91C1C")
        self.detail_text.grid(row=0, column=0, sticky="nsew")
        tsb = ttk.Scrollbar(result_frame, orient="vertical", command=self.detail_text.yview)
        self.detail_text.configure(yscrollcommand=tsb.set)
        tsb.grid(row=0, column=1, sticky="ns")
        self._append_detail("点击「一键自检」开始。自检使用临时小样本，不联网。\n")

        # ---------- 按钮 ----------
        btns = ttk.Frame(outer)
        btns.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        btns.columnconfigure(1, weight=1)
        self.btn_refresh = ttk.Button(btns, text="刷新状态", command=self.refresh_engines)
        self.btn_selftest = ttk.Button(btns, text="一键自检", command=self._start_selftest)
        self.btn_copy = ttk.Button(btns, text="复制详情", command=self._copy_details)
        self.btn_close = ttk.Button(btns, text="关闭", command=self._on_close)
        self.btn_refresh.grid(row=0, column=0, padx=(0, 6))
        self.btn_selftest.grid(row=0, column=1, sticky="w")
        self.btn_copy.grid(row=0, column=2, padx=(0, 6))
        self.btn_close.grid(row=0, column=3)

    def _center_on_parent(self) -> None:
        try:
            parent = self._parent
            w, h = 880, 640
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = max(parent.winfo_width(), 1), max(parent.winfo_height(), 1)
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            x = max(0, min(px + max(0, (pw - w) // 2), max(0, sw - w)))
            y = max(0, min(py + max(0, (ph - h) // 2), max(0, sh - h)))
            self.geometry(f"{w}x{h}+{x}+{y}")
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    # 引擎状态表
    # ------------------------------------------------------------------
    def refresh_engines(self) -> None:
        """重新探测所有引擎并填表（UI 线程同步调用）。"""
        if self._closed:
            return
        if self._running:
            try:
                self.status_var.set("自检运行中，结束后再刷新引擎状态")
            except tk.TclError:
                pass
            return
        try:
            self.config(cursor="watch")
            self.update_idletasks()
        except tk.TclError:
            pass
        try:
            rows = registry.engines_info(refresh=True)
        except Exception as exc:  # noqa: BLE001
            rows = []
            self._append_detail(f"引擎状态检查失败：{exc}\n", "fail")
        finally:
            try:
                self.config(cursor="")
            except tk.TclError:
                pass
        self._engine_rows = [r for r in (rows or []) if isinstance(r, dict)]
        try:
            items = self.engine_tree.get_children()
            if items:
                self.engine_tree.delete(*items)
            ok_count = 0
            for row in self._engine_rows:
                ok = bool(row.get("available"))
                ok_count += int(ok)
                version = str(row.get("version") or "").strip()
                reason = str(row.get("reason") or "").strip()
                if ok:
                    detail = version or "版本未知"
                else:
                    detail = reason or version or "原因未知"
                self.engine_tree.insert(
                    "",
                    "end",
                    values=(
                        row.get("name") or row.get("id") or "",
                        row.get("id") or "",
                        "可用" if ok else "不可用",
                        detail,
                        row.get("caps_count", 0),
                    ),
                    tags=() if ok else ("bad",),
                )
            summary = f"共 {len(self._engine_rows)} 个引擎，可用 {ok_count} 个"
            if not self._engine_rows:
                summary += "（尚未发现任何引擎）"
            self.status_var.set(summary)
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    # 文本区
    # ------------------------------------------------------------------
    def _append_detail(self, text: str, tag: str | None = None) -> None:
        if self._closed:
            return
        try:
            widget = self.detail_text
            widget.configure(state="normal")
            widget.insert("end", text, (tag,) if tag else ())
            widget.see("end")
            widget.configure(state="disabled")
        except tk.TclError:
            pass

    def _clear_detail(self) -> None:
        try:
            self.detail_text.configure(state="normal")
            self.detail_text.delete("1.0", "end")
            self.detail_text.configure(state="disabled")
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    # 一键自检
    # ------------------------------------------------------------------
    def _set_running_buttons(self, running: bool) -> None:
        state = "disabled" if running else "normal"
        try:
            self.btn_refresh.configure(state=state)
            self.btn_selftest.configure(state=state)
        except tk.TclError:
            pass

    def _start_selftest(self) -> None:
        if self._closed or self._running:
            return
        self._running = True
        self._results = None
        self._set_running_buttons(True)
        self._clear_detail()
        self._append_detail(f"[{time.strftime('%H:%M:%S')}] 开始一键自检（临时小样本，不联网）…\n")
        try:
            self.status_var.set("自检运行中…（可继续使用主窗口；完成后自动显示结果）")
        except tk.TclError:
            pass
        try:
            threading.Thread(
                target=self._selftest_worker, name="fmtconv-selftest-gui", daemon=True
            ).start()
        except Exception as exc:  # noqa: BLE001
            self._append_detail(f"无法启动自检线程：{exc}\n", "fail")
            self._finish_run("自检启动失败")
            return
        self._schedule_poll()

    def _selftest_worker(self) -> None:
        """后台线程：只调用纯 Python 的自检并把结果放入 queue，不碰任何 Tk。"""
        put = self._q.put
        try:
            from core.selftest import run_selftest
        except Exception:  # noqa: BLE001
            put(("error", "无法导入自检模块：\n" + traceback.format_exc(limit=6)))
            return
        try:
            results = run_selftest(log=lambda msg: put(("log", str(msg))))
            put(("done", results))
        except Exception:  # noqa: BLE001
            put(("error", "自检异常终止：\n" + traceback.format_exc(limit=8)))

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
                    self._append_detail(f"[{time.strftime('%H:%M:%S')}] {payload}\n")
                elif kind == "done":
                    self._on_done(payload)
                    finished = True
                elif kind == "error":
                    self._append_detail(str(payload) + "\n", "fail")
                    self._finish_run("自检异常终止，详情见下方")
                    finished = True
        except Exception:  # noqa: BLE001
            self._append_detail("界面刷新异常：\n" + traceback.format_exc(limit=6) + "\n", "fail")
            self._finish_run("自检界面刷新异常")
            finished = True
        if not finished and self._running:
            self._schedule_poll()

    def _on_done(self, results) -> None:
        data = results if isinstance(results, list) else []
        self._results = data
        self._append_detail("\n" + "=" * 64 + "\n自检结果\n" + "=" * 64 + "\n")
        passed = 0
        failed = 0
        if not data:
            self._append_detail("没有执行任何自检项（可能缺少可用引擎或测试样本生成失败）。\n", "fail")
        for item in data:
            if not isinstance(item, dict):
                failed += 1
                self._append_detail(f"[FAIL] 无效结果：{item!r}\n", "fail")
                continue
            ok = bool(item.get("ok"))
            engine = str(item.get("engine") or "?")
            test = str(item.get("test") or "?")
            detail = str(item.get("detail") or "").strip()
            if ok:
                passed += 1
            else:
                failed += 1
            self._append_detail(
                f"[{'PASS' if ok else 'FAIL'}] 引擎 {engine} ｜ {test}\n", "ok" if ok else "fail"
            )
            if detail:
                detail = detail.replace("\r\n", "\n").replace("\r", "\n")
                self._append_detail("        详情：" + detail.replace("\n", "\n        ") + "\n")
        total = len(data)
        summary = f"—— 汇总：通过 {passed} 项，失败 {failed} 项，共 {total} 项 ——"
        self._append_detail(summary + "\n", "ok" if (failed == 0 and total > 0) else "fail")
        self._finish_run(f"自检完成：通过 {passed} 项，失败 {failed} 项，共 {total} 项")

    def _finish_run(self, status_text: str) -> None:
        self._running = False
        self._set_running_buttons(False)
        try:
            self.status_var.set(status_text)
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    # 复制 / 关闭
    # ------------------------------------------------------------------
    def _copy_details(self) -> None:
        if self._closed:
            return
        try:
            content = self.detail_text.get("1.0", "end-1c").strip()
        except tk.TclError:
            return
        if self._results is None and not self._running:
            rows_text = ["名称\tID\t状态\t版本 / 说明\t能力数"]
            for row in self._engine_rows:
                ok = bool(row.get("available"))
                detail = row.get("version") if ok else (row.get("reason") or row.get("version") or "")
                rows_text.append(
                    "\t".join(
                        [
                            str(row.get("name") or ""),
                            str(row.get("id") or ""),
                            "可用" if ok else "不可用",
                            str(detail or ""),
                            str(row.get("caps_count", 0)),
                        ]
                    )
                )
            content = "\n".join(rows_text)
        try:
            self.clipboard_clear()
            self.clipboard_append(content)
            self.update_idletasks()
        except tk.TclError as exc:
            messagebox.showerror("复制失败", f"无法复制详情：{exc}", parent=self)
            return
        try:
            self.status_var.set(f"已复制详情到剪贴板（{len(content)} 字符）")
        except tk.TclError:
            pass

    def _on_close(self) -> None:
        if self._closed:
            return
        if self._running:
            try:
                if not messagebox.askyesno(
                    "自检运行中",
                    "一键自检仍在后台运行。\n关闭窗口不会中断后台自检，结束后会自动清理临时文件。\n\n确定关闭吗？",
                    parent=self,
                ):
                    return
            except tk.TclError:
                pass
        self._closed = True
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass
