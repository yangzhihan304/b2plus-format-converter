"""v1.2 历史记录：每次任务结束后保留输出文件夹（项目根 output_history.json）。

纯逻辑，不依赖 Tk；由 ui.main_window / ui.history_dialog 调用。

文件格式：JSON 列表（新的在前），每项：
    {
      "id": "12 位十六进制",
      "time": "2026-12-31T20:15:03+08:00",   # 本地 ISO8601 带时区
      "target": "pdf",                        # 逻辑目标格式
      "target_label": "PDF",                  # 界面显示标签
      "total": 3, "success": 2, "failed": 1, "cancelled": 0, "skipped": 0,
      "output_dirs": ["E:/out"],              # 去重、保留顺序
      "summary": "a.docx 等 3 个文件"          # 可选的任务摘要
    }

只存本地；文件不存在返回空；损坏 / 结构不对按空处理并写 WARN，不崩溃。
"""
from __future__ import annotations

import json
import os
import uuid
from datetime import datetime
from pathlib import Path

HISTORY_FILENAME = "output_history.json"
MAX_HISTORY = 50

STATUS_SUCCESS = "success"
STATUS_FAILED = "failed"
STATUS_CANCELLED = "cancelled"
STATUS_SKIPPED = "skipped"


def history_path(root) -> Path:
    """历史文件路径：<项目根>/output_history.json（root 可被测试重定向）。"""
    return Path(root) / HISTORY_FILENAME


def _default_warn(message: str) -> None:
    """默认告警出口：写应用日志；失败也不抛（历史功能不能拖垮主流程）。"""
    try:
        from core import logging_setup

        logging_setup.write("WARN", message)
    except Exception:  # noqa: BLE001
        pass


def now_iso() -> str:
    """本地时间 ISO8601，带时区偏移，精确到秒。"""
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _as_int(value, default: int = 0) -> int:
    if isinstance(value, bool):
        return default
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def clean_dirs(values) -> list[str]:
    """清洗目录列表：去掉空值，按（Windows 不区分大小写的）路径去重并保留首次出现顺序。"""
    out: list[str] = []
    seen: set[str] = set()
    for value in values or []:
        s = str(value or "").strip()
        if not s:
            continue
        try:
            key = os.path.normcase(os.path.normpath(s))
        except Exception:  # noqa: BLE001
            key = s
        if key in seen:
            continue
        seen.add(key)
        out.append(s)
    return out


def normalize_entry(raw) -> dict | None:
    """把一条原始记录整理成标准结构；缺少时间等关键字段时返回 None（跳过该条）。"""
    if not isinstance(raw, dict):
        return None
    time_text = raw.get("time")
    if not isinstance(time_text, str) or not time_text.strip():
        return None
    dirs = raw.get("output_dirs")
    if isinstance(dirs, str):
        dirs = [dirs]
    if not isinstance(dirs, (list, tuple)):
        dirs = []
    return {
        "id": str(raw.get("id") or uuid.uuid4().hex[:12]),
        "time": time_text.strip(),
        "target": str(raw.get("target") or ""),
        "target_label": str(raw.get("target_label") or ""),
        "total": _as_int(raw.get("total"), 0),
        "success": _as_int(raw.get("success"), 0),
        "failed": _as_int(raw.get("failed"), 0),
        "cancelled": _as_int(raw.get("cancelled"), 0),
        "skipped": _as_int(raw.get("skipped"), 0),
        "output_dirs": clean_dirs(dirs),
        "summary": str(raw.get("summary") or ""),
    }


def load_history(path, warn=None) -> list[dict]:
    """读取历史记录（新的在前）。

    - 文件不存在：[]（不告警）
    - JSON 损坏 / 顶层不是列表：告警（WARN）并返回 []
    - 个别条目结构不完整：跳过该条并告警，其余照常返回
    """
    p = Path(path)
    try:
        if not p.exists():
            return []
        text = p.read_text(encoding="utf-8-sig")
    except FileNotFoundError:
        return []
    except Exception as exc:  # noqa: BLE001
        (warn or _default_warn)(f"历史记录文件无法读取，已按空处理：{p}（{exc}）")
        return []
    try:
        data = json.loads(text)
    except Exception as exc:  # noqa: BLE001
        (warn or _default_warn)(f"历史记录文件损坏（JSON 解析失败），已按空处理：{p}（{exc}）")
        return []
    if not isinstance(data, list):
        (warn or _default_warn)(f"历史记录文件结构不正确（顶层应为列表），已按空处理：{p}")
        return []
    entries: list[dict] = []
    bad = 0
    for item in data:
        entry = normalize_entry(item)
        if entry is None:
            bad += 1
            continue
        entries.append(entry)
    if bad:
        (warn or _default_warn)(f"历史记录文件中有 {bad} 条结构不完整，已跳过：{p}")
    return entries[:MAX_HISTORY]


def _atomic_write(path, entries: list[dict]) -> None:
    """原子写：同目录 tmp 文件 + os.replace；失败清理 tmp 并向上抛。"""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_name(f"{p.name}.{uuid.uuid4().hex[:8]}.tmp")
    try:
        tmp.write_text(
            json.dumps(list(entries), ensure_ascii=False, indent=2), encoding="utf-8"
        )
        os.replace(tmp, p)
    except Exception:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise


def save_history(path, entries, max_items: int = MAX_HISTORY) -> list[dict]:
    """整体写入（规范化 + 截断），返回写入的列表。"""
    items: list[dict] = []
    for raw in entries or []:
        entry = normalize_entry(raw)
        if entry is not None:
            items.append(entry)
    if max_items and max_items > 0:
        items = items[:max_items]
    _atomic_write(path, items)
    return items


def append_history(path, entry, max_items: int = MAX_HISTORY, warn=None) -> list[dict]:
    """把一条新记录放到最前面（新的在前），保留最近 max_items 条，原子写；返回新列表。

    注意：它只写历史文件，不会去清空 / 删除任何输出文件夹。
    """
    normalized = normalize_entry(entry)
    if normalized is None:
        raise ValueError("历史记录条目缺少有效的时间字段")
    existing = load_history(path, warn=warn)
    items = [normalized] + existing
    if max_items and max_items > 0:
        items = items[:max_items]
    _atomic_write(path, items)
    return items


def clear_history(path) -> None:
    """清空历史：删除历史文件（不存在则忽略）。不触碰任何输出文件夹。"""
    try:
        Path(path).unlink()
    except FileNotFoundError:
        pass


def latest_success_dir(entries) -> str:
    """历史记录（新的在前）里最近一次「有成功任务」的输出目录；没有返回空串。

    只看 success > 0 且 output_dirs 非空的记录；多目录取第一个。
    供主窗口「打开输出文件夹」/关闭时保存 last_output_dir 的安全回退使用。
    """
    for entry in entries or []:
        if not isinstance(entry, dict):
            continue
        if _as_int(entry.get("success"), 0) <= 0:
            continue
        dirs = [str(d).strip() for d in (entry.get("output_dirs") or []) if str(d).strip()]
        if dirs:
            return dirs[0]
    return ""


def _job_status(job) -> str:
    return str(getattr(job, "status", "") or "").lower()


def _job_output_dirs(job) -> list[str]:
    """一个成功任务的输出文件夹：优先输出文件父目录，解析不到再用 job.output_dir。"""
    dirs: list[str] = []
    outputs = list(getattr(job, "outputs", []) or [])
    for out in outputs:
        s = str(out or "").strip()
        if not s:
            continue
        try:
            p = Path(s)
            d = p if p.is_dir() else p.parent
            d_text = str(d)
        except Exception:  # noqa: BLE001
            continue
        if d_text and d_text != ".":
            dirs.append(d_text)
    if not dirs:
        od = str(getattr(job, "output_dir", "") or "").strip()
        if od:
            dirs.append(od)
    return dirs


def _job_name(job) -> str:
    try:
        name = str(getattr(job, "name", "") or "")
    except Exception:  # noqa: BLE001
        name = ""
    if not name:
        src = str(getattr(job, "src", "") or "")
        if src:
            try:
                name = Path(src).name
            except Exception:  # noqa: BLE001
                name = ""
    return name


def collect_output_dirs(jobs, fallback_dirs=()) -> list[str]:
    """汇总一次任务结束时的输出文件夹（去重、保留顺序）。

    1. 成功任务的输出文件父目录（输出本身是目录时取该目录）；没有 outputs 用 job.output_dir；
    2. 仍为空时：任一任务记录过的 job.output_dir（失败 / 取消时至少保留用户指定的输出目录）；
    3. 仍为空时：调用方给的兜底目录（当次 _last_opened_dir、输出目录输入框）。
    """
    jobs = list(jobs or [])
    dirs: list[str] = []
    for job in jobs:
        if _job_status(job) == STATUS_SUCCESS:
            dirs.extend(_job_output_dirs(job))
    if not dirs:
        for job in jobs:
            od = str(getattr(job, "output_dir", "") or "").strip()
            if od:
                dirs.append(od)
    if not dirs:
        # 兜底只取第一个非空目录（优先当次 _last_opened_dir，其次输出目录输入框）
        for d in fallback_dirs or []:
            s = str(d or "").strip()
            if s:
                dirs.append(s)
                break
    return clean_dirs(dirs)


def build_history_entry(
    jobs,
    target: str = "",
    target_label: str = "",
    fallback_dirs=(),
    timestamp=None,
) -> dict:
    """由一次任务结束时的 jobs 构造历史条目（纯函数，不读写磁盘）。"""
    jobs = list(jobs or [])
    total = len(jobs)
    success = sum(1 for j in jobs if _job_status(j) == STATUS_SUCCESS)
    failed = sum(1 for j in jobs if _job_status(j) == STATUS_FAILED)
    cancelled = sum(1 for j in jobs if _job_status(j) == STATUS_CANCELLED)
    skipped = sum(1 for j in jobs if _job_status(j) == STATUS_SKIPPED)
    names = [n for n in (_job_name(j) for j in jobs) if n]
    if not names:
        summary = ""
    elif len(names) == 1:
        summary = names[0]
    else:
        summary = f"{names[0]} 等 {len(names)} 个文件"
    if timestamp is None:
        time_text = now_iso()
    elif isinstance(timestamp, datetime):
        dt = timestamp if timestamp.tzinfo is not None else timestamp.astimezone()
        time_text = dt.isoformat(timespec="seconds")
    else:
        time_text = str(timestamp)
    return {
        "id": uuid.uuid4().hex[:12],
        "time": time_text,
        "target": str(target or ""),
        "target_label": str(target_label or ""),
        "total": total,
        "success": success,
        "failed": failed,
        "cancelled": cancelled,
        "skipped": skipped,
        "output_dirs": collect_output_dirs(jobs, fallback_dirs),
        "summary": summary,
    }
