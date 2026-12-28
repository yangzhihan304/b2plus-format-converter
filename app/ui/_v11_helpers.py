"""v1.1 界面辅助函数：队列记忆（项目根 queue_state.json）的原子读写。

纯逻辑，不依赖 Tk；由 ui.main_window 调用。
格式：JSON 列表，每项 {"src", "target", "output_dir", "status"}。
"""
from __future__ import annotations

import json
import os
import uuid
from pathlib import Path

QUEUE_STATE_FILENAME = "queue_state.json"


def queue_state_path(root) -> Path:
    """队列状态文件路径：<项目根>/queue_state.json。"""
    return Path(root) / QUEUE_STATE_FILENAME


def build_state_items(jobs, default_target: str = "") -> list[dict]:
    """把队列里的「未完成」任务（status 不是 success）序列化为列表，保持顺序。

    target 优先取任务自身的 target；未开始过的 queued 任务通常为空，
    此时用界面当前选中的目标（default_target）兜底，便于重开后恢复选择。
    """
    items: list[dict] = []
    for job in jobs:
        status = str(getattr(job, "status", "") or "")
        if status == "success":
            continue
        src = str(getattr(job, "src", "") or "")
        if not src:
            continue
        target = str(getattr(job, "target", "") or "") or str(default_target or "")
        items.append(
            {
                "src": src,
                "target": target,
                "output_dir": str(getattr(job, "output_dir", "") or ""),
                "status": status or "queued",
            }
        )
    return items


def save_queue_state(path, items) -> int:
    """原子写入队列状态。items 为空时删除文件；返回写入的条目数。"""
    p = Path(path)
    if not items:
        delete_queue_state(p)
        return 0
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_name(f"{p.name}.{uuid.uuid4().hex[:8]}.tmp")
    try:
        tmp.write_text(
            json.dumps(list(items), ensure_ascii=False, indent=2), encoding="utf-8"
        )
        os.replace(tmp, p)
    except Exception:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise
    return len(items)


def delete_queue_state(path) -> None:
    try:
        Path(path).unlink()
    except FileNotFoundError:
        pass


def load_queue_state(path):
    """读取并做基本校验，返回 (exists, entries, corrupt)。

    - 文件不存在： (False, [], False)
    - JSON 损坏 / 顶层不是列表： (True, [], True)
    - entries：仅结构基本合法的条目（dict 且 src 为非空字符串）；
      损坏/不完整的条目跳过（由调用方再检查文件是否存在）。
    """
    p = Path(path)
    try:
        if not p.exists():
            return False, [], False
        raw = p.read_text(encoding="utf-8-sig")
        data = json.loads(raw)
    except FileNotFoundError:
        return False, [], False
    except Exception:
        return True, [], True
    if not isinstance(data, list):
        return True, [], True
    entries: list[dict] = []
    for item in data:
        if not isinstance(item, dict):
            continue
        src = item.get("src")
        if not isinstance(src, str) or not src.strip():
            continue
        target = item.get("target", "")
        output_dir = item.get("output_dir", "")
        status = item.get("status", "queued")
        entries.append(
            {
                "src": src.strip(),
                "target": target if isinstance(target, str) else "",
                "output_dir": output_dir if isinstance(output_dir, str) else "",
                "status": str(status or "queued").lower(),
            }
        )
    return True, entries, False
