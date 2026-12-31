"""队列数据模型：文件收集、去重与共同目标计算（纯逻辑，不依赖 Tk）。

MainWindow 只负责界面，并把选中的目标格式 / 输出目录写到 Job 上。
Job 的状态由 ConversionRunner 的后台线程写入；本模块不修改状态。
"""
from __future__ import annotations

import os
from typing import Iterable, Iterator

from core import registry
from core.job import Job

# 目录递归时忽略的系统/临时文件名（小写比较）
_IGNORED_NAMES = {"thumbs.db", "desktop.ini", ".ds_store"}


def _norm_key(path: str) -> str:
    """去重键：绝对路径 + 规范分隔符 + Windows 下忽略大小写。"""
    return os.path.normcase(os.path.normpath(os.path.abspath(str(path))))


def _is_hidden_or_temp(name: str) -> bool:
    """以 . 或 ~ 开头的（隐藏文件、Office 锁文件 ~$xxx.docx 等）与系统文件。"""
    if not name:
        return True
    low = name.lower()
    if name.startswith(".") or name.startswith("~"):
        return True
    return low in _IGNORED_NAMES


class QueueModel:
    """待转换文件队列。"""

    def __init__(self) -> None:
        self.jobs: list[Job] = []
        self._keys: set[str] = set()
        # 最近一次 add_paths 的统计（供界面提示，非必需接口）
        self.last_added = 0
        self.last_duplicates = 0
        self.last_unsupported = 0
        self.last_hidden = 0
        # v1.2：最近一次 add_paths 里「不存在 / 不是本机文件」的路径数（如从压缩包内部
        # 或临时位置拖出的虚拟路径），供界面给出明确原因。
        self.last_nonexistent = 0

    # ---------- 添加 ----------
    def add_paths(self, paths: Iterable[str]) -> int:
        """接受文件与目录（目录递归），返回新增 Job 数量。

        - 显式选择的文件一律加入（即使当前没有引擎支持），这样队列里能看到
          明确的失败原因；目录递归时只加入扩展名出现在 capabilities_matrix() 的文件。
        - 目录里的隐藏文件 / 临时文件跳过。
        - 同一绝对路径只加入一次（忽略大小写）。
        """
        before = len(self.jobs)
        self.last_added = self.last_duplicates = self.last_unsupported = self.last_hidden = 0
        self.last_nonexistent = 0
        if paths is None:
            return 0
        if isinstance(paths, (str, bytes, os.PathLike)):
            paths = [paths]
        supported_exts = self._supported_exts()
        for raw in paths:
            if not raw:
                continue
            try:
                path = os.path.abspath(str(raw))
            except (OSError, ValueError):
                self.last_nonexistent += 1
                continue
            if os.path.isdir(path):
                self._add_directory(path, supported_exts)
            elif os.path.isfile(path):
                self._add_file(path)
            else:
                # 不存在的路径不加入队列（例如失效的快捷方式、压缩包内部的虚拟路径），
                # 但计数以便界面告诉用户「为什么没加进来」。
                self.last_nonexistent += 1
        self.last_added = len(self.jobs) - before
        return self.last_added

    def _supported_exts(self) -> set[str]:
        """当前注册表里出现过的源扩展名（不检查可用性）。"""
        try:
            matrix = registry.capabilities_matrix() or {}
            return {str(k).lower().lstrip(".") for k in matrix.keys() if str(k).strip()}
        except Exception:
            return set()

    @staticmethod
    def _ext_of(path: str) -> str:
        return os.path.splitext(path)[1].lstrip(".").lower()

    def _add_file(self, abs_path: str) -> bool:
        key = _norm_key(abs_path)
        if key in self._keys:
            self.last_duplicates += 1
            return False
        self.jobs.append(Job(src=abs_path))
        self._keys.add(key)
        return True

    def _add_directory(self, directory: str, supported_exts: set[str]) -> None:
        for root, dirs, files in os.walk(
            directory, topdown=True, onerror=lambda _exc: None, followlinks=False
        ):
            # 跳过隐藏/临时目录（.git、~ 临时目录等），并排序保证加入顺序稳定
            dirs[:] = sorted(d for d in dirs if not _is_hidden_or_temp(d))
            for name in sorted(files):
                if _is_hidden_or_temp(name):
                    self.last_hidden += 1
                    continue
                if self._ext_of(name) not in supported_exts:
                    self.last_unsupported += 1
                    continue
                self._add_file(os.path.abspath(os.path.join(root, name)))

    def add_job(self, job: Job) -> bool:
        """加入一个现成的 Job（供队列恢复使用）：统一为绝对路径、去重。

        返回是否实际加入。不会清空或改写 job.target / output_dir / status 之外的内容。
        """
        raw_src = str(job.src or "").strip()
        if not raw_src:
            return False
        try:
            abs_path = os.path.abspath(raw_src)
        except (OSError, ValueError, TypeError):
            return False
        if not abs_path:
            return False
        key = _norm_key(abs_path)
        if key in self._keys:
            self.last_duplicates += 1
            return False
        job.src = abs_path
        self.jobs.append(job)
        self._keys.add(key)
        return True

    # ---------- 移除 ----------
    def remove(self, indices) -> int:
        """按索引移除（可迭代或单个 int），返回实际移除数量。"""
        if isinstance(indices, int):
            indices = [indices]
        try:
            idxs = {int(i) for i in indices}
        except (TypeError, ValueError):
            return 0
        removed = 0
        for i in sorted(idxs, reverse=True):
            if 0 <= i < len(self.jobs):
                job = self.jobs.pop(i)
                self._keys.discard(_norm_key(job.src))
                removed += 1
        return removed

    def clear(self) -> None:
        self.jobs.clear()
        self._keys.clear()

    # ---------- 查询 ----------
    def __len__(self) -> int:
        return len(self.jobs)

    def __iter__(self) -> Iterator[Job]:
        return iter(self.jobs)

    def __getitem__(self, index):
        return self.jobs[index]

    def common_targets(self, refresh: bool = False) -> list[str]:
        """队列里所有文件共同可用的目标（注册表生成）。空队列返回 []。"""
        exts = [j.ext for j in self.jobs]
        if not exts:
            return []
        try:
            return list(registry.common_targets(exts, refresh=refresh))
        except Exception:
            return []

    def ext_counts(self) -> dict[str, int]:
        """{扩展名小写: 数量}，无扩展名的键为 ''。供界面状态提示。"""
        counts: dict[str, int] = {}
        for job in self.jobs:
            ext = job.ext
            counts[ext] = counts.get(ext, 0) + 1
        return counts
