"""v1.2 历史记录窗口：列出每次任务结束后的输出文件夹，可打开 / 复制路径 / 清空历史。

数据来自项目根 output_history.json（见 ui._history_helpers）。
非模态：关闭后再点主窗口「历史」会重新读取文件并刷新。
所有 Tk 操作都在主线程；写历史只在主窗口 _finalize_run（主线程）里发生。
"""
from __future__ import annotations

import os
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

from core import config as config_mod
from ui._history_helpers import (
    MAX_HISTORY,
    clear_history,
    history_path,
    load_history,
)

DIR_DISPLAY_LIMIT = 56


def _shorten(text, limit: int = DIR_DISPLAY_LIMIT) -> str:
    """路径显示截断：保留结尾（文件夹名更有辨识度），前面加省略号；完整路径见详情/复制。"""
    s = str(text or "")
    if len(s) <= limit:
        return s
    return "…" + s[-(limit - 1):]


def time_text(entry: dict) -> str:
    s = str((entry or {}).get("time") or "")
    return s.replace("T", " ", 1) if s else "—"


def target_text(entry: dict) -> str:
    e = entry or {}
    label = str(e.get("target_label") or "").strip()
    if label:
        return label
    target = str(e.get("target") or "").strip()
    return target.upper() if target else "—"


def counts_text(entry: dict) -> str:
    e = entry or {}
    parts = [f"成功 {int(e.get('success') or 0)}", f"失败 {int(e.get('failed') or 0)}"]
    cancelled = int(e.get("cancelled") or 0)
    skipped = int(e.get("skipped") or 0)
    if cancelled:
        parts.append(f"取消 {cancelled}")
    if skipped:
        parts.append(f"跳过 {skipped}")
    return " / ".join(parts)


def dirs_text(entry: dict) -> str:
    dirs = [str(d) for d in ((entry or {}).get("output_dirs") or []) if str(d).strip()]
    if not dirs:
        return "（无输出文件夹）"
    if len(dirs) > 1:
        return f"{_shorten(dirs[0])} 等 {len(dirs)} 个文件夹"
    return _shorten(dirs[0])


def entry_dirs(entry: dict) -> list[str]:
    return [str(d) for d in ((entry or {}).get("output_dirs") or []) if str(d).strip()]


class HistoryDialog(tk.Toplevel):
    """历史记录窗口（非模态）。"""

    def __init__(self, parent, log_cb=None, path=None):
        super().__init__(parent)
        self._log_cb = log_cb
        self._path = Path(path) if path is not None else history_path(config_mod.ROOT)
        self.entries: list[dict] = []
        self.title("历史记录 — 输出文件夹")
        try:
            self.transient(parent)
        except tk.TclError:
            pass
        self.geometry("900x440")
        self.minsize(720, 340)
        self._build_ui()
        self.refresh()
        self.protocol("WM_DELETE_WINDOW", self.close)
        try:
            self.bind("<Escape>", lambda _e: self.close())
        except tk.TclError:
            pass

    # ---------- 界面 ----------
    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        ttk.Label(
            self,
            text="每次任务结束（成功 / 失败 / 取消）都会在这里留一条记录；"
            "清空队列或关闭程序不会删除历史。只记录输出文件夹，不保存文件内容。",
            foreground="#374151",
        ).grid(row=0, column=0, sticky="w", padx=10, pady=(10, 4))

        frame = ttk.Frame(self)
        frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=4)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        cols = ("time", "target", "counts", "dirs")
        self.tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="browse", height=11)
        spec = (
            ("time", "时间", 165, 140, "w", False),
            ("target", "目标", 130, 80, "w", False),
            ("counts", "成功 / 失败", 155, 110, "center", False),
            ("dirs", "输出文件夹（双击打开）", 390, 200, "w", True),
        )
        for col, title, width, minwidth, anchor, stretch in spec:
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, minwidth=minwidth, anchor=anchor, stretch=stretch)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Double-1>", lambda _e: self.open_selected())

        self.detail_var = tk.StringVar(master=self, value="")
        self.detail_label = ttk.Label(
            self,
            textvariable=self.detail_var,
            foreground="#4B5563",
            justify="left",
            wraplength=860,
        )
        self.detail_label.grid(row=2, column=0, sticky="ew", padx=10, pady=(4, 2))

        btns = ttk.Frame(self)
        btns.grid(row=3, column=0, sticky="ew", padx=10, pady=(4, 6))
        self._btn_open = ttk.Button(btns, text="打开此文件夹", command=self.open_selected)
        self._btn_copy = ttk.Button(btns, text="复制路径", command=self.copy_selected)
        self._btn_clear = ttk.Button(btns, text="清空历史", command=self.clear_all)
        self._btn_close = ttk.Button(btns, text="关闭", command=self.close)
        for btn in (self._btn_open, self._btn_copy):
            btn.pack(side="left", padx=(0, 6))
        self._btn_close.pack(side="right")
        self._btn_clear.pack(side="right", padx=(0, 6))

        self.status_var = tk.StringVar(master=self, value="")
        ttk.Label(self, textvariable=self.status_var, foreground="#374151", anchor="w").grid(
            row=4, column=0, sticky="ew", padx=10, pady=(0, 8)
        )

    # ---------- 数据 ----------
    def _warn(self, message: str) -> None:
        cb = self._log_cb
        if callable(cb):
            try:
                cb("WARN", message)
                return
            except Exception:  # noqa: BLE001
                pass
        try:
            from core import logging_setup

            logging_setup.write("WARN", message)
        except Exception:  # noqa: BLE001
            pass

    def refresh(self) -> None:
        """重新读取历史文件并刷新列表、清空详情（关闭后再打开也会走到这里）。"""
        self.entries = load_history(self._path, warn=self._warn)
        try:
            items = self.tree.get_children()
            if items:
                self.tree.delete(*items)
            for idx, entry in enumerate(self.entries):
                self.tree.insert(
                    "",
                    "end",
                    iid=f"h{idx}",
                    values=(
                        time_text(entry),
                        target_text(entry),
                        counts_text(entry),
                        dirs_text(entry),
                    ),
                )
            self._set_detail("")
            if self.entries:
                self._set_status(
                    f"共 {len(self.entries)} 条历史记录（最多保留最近 {MAX_HISTORY} 条，新的在前）"
                )
            else:
                self._set_status("暂无历史记录：完成一次转换任务后，输出文件夹会自动记在这里。")
        except tk.TclError:
            pass

    def _set_status(self, text: str) -> None:
        try:
            self.status_var.set(str(text))
        except tk.TclError:
            pass

    def _set_detail(self, text: str) -> None:
        try:
            self.detail_var.set(str(text or ""))
        except tk.TclError:
            pass

    def _on_select(self, _event=None) -> None:
        entry = self.selected_entry()
        if entry is None:
            self._set_detail("")
            return
        dirs = entry_dirs(entry)
        lines = [
            f"摘要：{entry.get('summary') or '（无）'}    共 {int(entry.get('total') or 0)} 个文件"
        ]
        if dirs:
            lines.append("完整输出文件夹：")
            lines.extend(f"  {d}" for d in dirs)
        else:
            lines.append("完整输出文件夹：（无）")
        self._set_detail("\n".join(lines))

    def selected_entry(self) -> dict | None:
        try:
            sel = self.tree.selection()
        except tk.TclError:
            return None
        if not sel:
            return None
        text = str(sel[0])
        if not text.startswith("h"):
            return None
        try:
            idx = int(text[1:])
        except ValueError:
            return None
        if 0 <= idx < len(self.entries):
            return self.entries[idx]
        return None

    # ---------- 动作 ----------
    def open_selected(self) -> bool:
        entry = self.selected_entry()
        if entry is None:
            messagebox.showinfo("未选择", "请先在列表中选中一条历史记录。", parent=self)
            return False
        return self.open_entry(entry)

    def open_entry(self, entry: dict) -> bool:
        """打开一条记录的输出文件夹；多条目录时先让用户选；目录不存在给中文提示不崩溃。"""
        dirs = entry_dirs(entry)
        if not dirs:
            messagebox.showinfo("没有输出文件夹", "这条历史记录没有可打开的文件夹。", parent=self)
            return False
        folder = dirs[0]
        if len(dirs) > 1:
            chosen = self._choose_dir(dirs)
            if not chosen:
                return False
            folder = str(chosen)
        if not os.path.isdir(folder):
            messagebox.showwarning(
                "文件夹不存在",
                f"输出文件夹不存在（可能已被移动或删除）：\n{folder}",
                parent=self,
            )
            return False
        try:
            os.startfile(folder)  # type: ignore[attr-defined]
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开", f"无法打开输出文件夹：\n{folder}\n{exc}", parent=self)
            return False
        self._set_status(f"已打开输出文件夹：{folder}")
        return True

    def _choose_dir(self, dirs: list[str]) -> str | None:
        """多输出文件夹时的小选择窗（模态），返回所选目录或 None。"""
        win = tk.Toplevel(self)
        win.title("选择输出文件夹")
        win.transient(self)
        win.geometry("780x260")
        ttk.Label(
            win, text="这次任务有多个输出文件夹，请选择要打开的一个（完整路径如下）："
        ).pack(anchor="w", padx=10, pady=(10, 4))
        lb = tk.Listbox(win, height=8, exportselection=False)
        for d in dirs:
            lb.insert("end", d)
        lb.selection_set(0)
        lb.pack(fill="both", expand=True, padx=10, pady=4)
        result = {"dir": None}

        def ok(_event=None):
            sel = lb.curselection()
            if sel:
                result["dir"] = dirs[int(sel[0])]
            win.destroy()

        btns = ttk.Frame(win)
        btns.pack(fill="x", padx=10, pady=(4, 10))
        ttk.Button(btns, text="打开所选", command=ok).pack(side="right")
        ttk.Button(btns, text="取消", command=win.destroy).pack(side="right", padx=(0, 6))
        lb.bind("<Double-1>", ok)
        try:
            win.grab_set()
        except tk.TclError:
            pass
        try:
            self.wait_window(win)
        except tk.TclError:
            pass
        return result["dir"]

    def copy_entry_text(self, entry: dict) -> str:
        return "\n".join(entry_dirs(entry))

    def _write_clipboard(self, text: str) -> None:
        self.clipboard_clear()
        self.clipboard_append(text)
        try:
            self.update_idletasks()
        except tk.TclError:
            pass

    def copy_selected(self) -> bool:
        entry = self.selected_entry()
        if entry is None:
            messagebox.showinfo("未选择", "请先在列表中选中一条历史记录。", parent=self)
            return False
        text = self.copy_entry_text(entry)
        if not text:
            messagebox.showinfo("没有输出文件夹", "这条历史记录没有可复制的路径。", parent=self)
            return False
        try:
            self._write_clipboard(text)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("复制失败", f"复制路径失败：{exc}", parent=self)
            return False
        count = len(text.splitlines())
        if count > 1:
            self._set_status(f"已复制 {count} 个路径到剪贴板")
        else:
            self._set_status(f"已复制路径：{text}")
        return True

    def clear_all(self) -> bool:
        if not self.entries:
            self._set_status("历史记录已经是空的")
            return False
        try:
            if not messagebox.askyesno(
                "清空历史",
                "确定清空全部历史记录吗？\n只删除历史记录，不会删除已生成的文件和输出文件夹。",
                parent=self,
            ):
                return False
        except tk.TclError:
            return False
        try:
            clear_history(self._path)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("清空失败", f"清空历史记录失败：\n{exc}", parent=self)
            return False
        self.refresh()
        self._set_status("历史记录已清空（已生成的文件和输出文件夹不受影响）")
        return True

    def close(self) -> None:
        try:
            self.destroy()
        except tk.TclError:
            pass


def open_history_dialog(parent, log_cb=None, path=None) -> HistoryDialog:
    """工厂：创建历史记录窗口（非模态）。"""
    return HistoryDialog(parent, log_cb=log_cb, path=path)
