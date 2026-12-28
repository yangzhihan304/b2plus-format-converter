"""Job 数据结构与状态机（v1：单后台线程串行处理队列）。"""
from __future__ import annotations

import uuid
from dataclasses import dataclass, field
from pathlib import Path

# 状态常量
QUEUED = "queued"
RUNNING = "running"
SUCCESS = "success"
FAILED = "failed"
SKIPPED = "skipped"
CANCELLED = "cancelled"

STATUS_TEXT = {
    QUEUED: "等待中",
    RUNNING: "转换中",
    SUCCESS: "成功",
    FAILED: "失败",
    SKIPPED: "已跳过",
    CANCELLED: "已取消",
}


@dataclass
class Job:
    src: str
    target: str = ""
    output_dir: str = ""
    status: str = QUEUED
    engine: str = ""
    message: str = ""
    outputs: list = field(default_factory=list)
    extras: list = field(default_factory=list)   # 合并类任务（多图→PDF、PDF 合并、打包 zip）的其余输入
    obsidian_copies: list = field(default_factory=list)   # v1.1：Markdown 额外复制到 Obsidian 库的路径
    id: str = field(default_factory=lambda: uuid.uuid4().hex[:10])

    @property
    def path(self) -> Path:
        return Path(self.src)

    @property
    def name(self) -> str:
        return self.path.name

    @property
    def stem(self) -> str:
        return self.path.stem

    @property
    def ext(self) -> str:
        return self.path.suffix.lstrip(".").lower()

    @property
    def status_text(self) -> str:
        return STATUS_TEXT.get(self.status, self.status)

    def reset_for_run(self) -> None:
        self.status = QUEUED
        self.engine = ""
        self.message = ""
        self.outputs = []
        self.obsidian_copies = []
