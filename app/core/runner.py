"""后台工作线程：串行处理队列，失败自动降级到下一个引擎，原子落盘，可取消。"""
from __future__ import annotations

import os
import queue
import re
import shutil
import threading
import traceback
import uuid
from pathlib import Path

from core import config as config_mod
from core import job as job_mod
from core import registry
from engines.base import CancelledError, ConversionError, JobContext

_OBSIDIAN_IMAGE_SUFFIXES = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif")


class ConversionRunner:
    """一次只跑一个后台线程；UI 线程通过轮询本对象的只读属性刷新界面。"""

    def __init__(self, log_fn=None):
        self._log_fn = log_fn or (lambda msg: None)
        self._thread: threading.Thread | None = None
        self._cancel = threading.Event()
        self._lock = threading.Lock()
        self.jobs: list = []
        self.total = 0
        self.index = 0              # 0-based 当前任务下标
        self.fraction = 0.0         # 当前任务进度 0..1
        self.running = False
        self.finished = False
        self.cancelled = False
        self._config: dict = {}
        self._target = ""
        self._merge = False

    # ---------- 控制 ----------
    def start(self, jobs, target: str, merge: bool = False) -> bool:
        if self.running:
            return False
        self.jobs = list(jobs)
        self._target = (target or "").lower().lstrip(".")
        self._merge = bool(merge)
        self.total = len(self.jobs)
        self.index = 0
        self.fraction = 0.0
        self.finished = False
        self.cancelled = False
        self._cancel.clear()
        self._config = config_mod.load()
        registry.invalidate()
        self.running = True
        self._thread = threading.Thread(target=self._run, name="fmtconv-worker", daemon=True)
        self._thread.start()
        return True

    def cancel(self) -> None:
        self._cancel.set()

    def is_busy(self) -> bool:
        return bool(self.running and self._thread is not None and self._thread.is_alive())

    def join(self, timeout: float | None = None) -> None:
        if self._thread is not None:
            self._thread.join(timeout)

    @property
    def overall(self) -> float:
        if self.total <= 0:
            return 0.0
        done = self.index
        cur = self.fraction if self.running else (1.0 if self.finished and not self.cancelled else 0.0)
        return max(0.0, min(1.0, (done + cur) / self.total))

    def snapshot(self) -> tuple[int, int, str, bool]:
        """返回 (进度计数, 总数, 当前文件名, 是否在运行)。"""
        cur = ""
        if 0 <= self.index < len(self.jobs):
            cur = self.jobs[self.index].name
        return min(self.index, self.total), self.total, cur, self.running

    def _log(self, msg: str, level: str = "INFO") -> None:
        try:
            self._log_fn(level, msg)
        except Exception:
            pass

    # ---------- 工作线程 ----------
    def _run(self) -> None:
        try:
            if self._merge and len(self.jobs) > 1:
                self._run_merged(self.jobs)
                if self._cancel.is_set():
                    self.cancelled = True
                return
            for i, job in enumerate(self.jobs):
                with self._lock:
                    self.index = i
                    self.fraction = 0.0
                if self._cancel.is_set():
                    job.status = job_mod.CANCELLED
                    job.message = "用户已取消"
                    continue
                self._process(job)
            if self._cancel.is_set():
                self.cancelled = True
        finally:
            with self._lock:
                self.running = False
                self.finished = True
            self._cleanup_tmp_root()

    def _run_merged(self, members) -> None:
        """把队列里的多个文件合并成一次操作（多图→一个 PDF、PDF 合并、打包 zip）。"""
        base = members[0]
        with self._lock:
            self.index = 0
            self.fraction = 0.0
        group = job_mod.Job(
            src=base.src,
            target=base.target or self._target,
            output_dir=base.output_dir,
            extras=[m.src for m in members[1:]],
        )
        self._process(group)
        with self._lock:
            self.index = len(members)
            self.fraction = 1.0 if group.status == job_mod.SUCCESS else 0.0
        for m in members:
            m.status = group.status
            m.engine = group.engine
            m.message = group.message
            m.outputs = list(group.outputs)
            m.target = group.target

    def _process(self, job) -> None:
        job.status = job_mod.RUNNING
        job.engine = ""
        job.message = ""
        job.outputs = []

        src = Path(job.src)
        if not src.exists() or not src.is_file():
            job.status = job_mod.FAILED
            job.message = f"源文件不存在：{src}"
            self._log(f"[{job.name}] 失败：{job.message}", "ERROR")
            return
        try:
            if src.stat().st_size == 0:
                job.status = job_mod.FAILED
                job.message = "源文件为空（0 字节），无法转换"
                self._log(f"[{job.name}] 失败：{job.message}", "ERROR")
                return
        except OSError as exc:
            job.status = job_mod.FAILED
            job.message = f"无法读取源文件：{exc}"
            return

        out_dir = Path(job.output_dir) if job.output_dir else src.parent
        try:
            out_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            job.status = job_mod.FAILED
            job.message = f"无法创建输出文件夹 {out_dir}：{exc}"
            self._log(f"[{job.name}] 失败：{job.message}", "ERROR")
            return
        job.output_dir = str(out_dir)

        target = job.target or self._target
        chain = registry.engines_for(job.ext, target, refresh=False)
        if not chain:
            job.status = job_mod.FAILED
            job.message = f"没有可用引擎支持 {job.ext or '(无扩展名)'} → {target or '(未指定)'}"
            self._log(f"[{job.name}] 失败：{job.message}", "ERROR")
            return

        tmp_root = config_mod.ROOT / "tmp"
        scratch = tmp_root / f"{job.id}_{uuid.uuid4().hex[:6]}"
        errors = []
        for eng in chain:
            if self._cancel.is_set():
                job.status = job_mod.CANCELLED
                job.message = "用户已取消"
                self._log(f"[{job.name}] 已取消", "WARN")
                return
            job.engine = eng.name or eng.id
            self._log(f"[{job.name}] 使用引擎：{job.engine}（{job.ext} → {target}）")

            def _log_cb(msg, _eng=eng, _job=job):
                self._log(f"[{_job.name}][{_eng.name}] {msg}")

            def _progress_cb(v):
                with self._lock:
                    self.fraction = max(0.0, min(1.0, v * 0.95))

            ctx = JobContext(job, scratch, self._cancel, log=_log_cb, progress=_progress_cb, config=self._config)
            try:
                outputs = eng.convert(job, ctx) or []
                outputs = [Path(p) for p in outputs]
                if not outputs:
                    raise ConversionError("引擎没有产出任何文件")
                for p in outputs:
                    if not p.exists():
                        raise ConversionError(f"引擎声明的产物不存在：{p.name}")
                    if p.is_file() and p.stat().st_size == 0:
                        raise ConversionError(f"产物为空文件：{p.name}")
                    if p.is_dir() and not any(p.rglob("*")):
                        raise ConversionError(f"产物目录为空：{p.name}")
                final_paths = []
                for p in outputs:
                    dest = self._install_output(p, out_dir)
                    final_paths.append(dest)
                copies = self._post_obsidian(final_paths)
                job.outputs = [str(p) for p in final_paths]
                job.obsidian_copies = [str(p) for p in copies]
                job.status = job_mod.SUCCESS
                job.message = "；".join(str(p) for p in final_paths)
                if copies:
                    job.message += "；已复制到 Obsidian 库：" + "；".join(str(p) for p in copies)
                with self._lock:
                    self.fraction = 1.0
                for p in final_paths:
                    self._log(f"[{job.name}] 完成：{src} → {p}")
                return
            except CancelledError:
                job.status = job_mod.CANCELLED
                job.message = "用户已取消"
                self._log(f"[{job.name}] 已取消（引擎：{job.engine}）", "WARN")
                self._cleanup_dir(scratch)
                return
            except ConversionError as exc:
                errors.append(f"{job.engine}：{exc}")
                self._log(f"[{job.name}] 引擎 {job.engine} 失败：{exc}" + ("，尝试下一个引擎" if eng is not chain[-1] else ""), "WARN")
            except Exception as exc:  # 适配器 Bug 不应中断队列
                errors.append(f"{job.engine}：{exc}")
                self._log(f"[{job.name}] 引擎 {job.engine} 异常：{exc}\n{traceback.format_exc(limit=3)}", "ERROR")
            finally:
                self._cleanup_dir(scratch)

        self._cleanup_dir(scratch)
        job.status = job_mod.FAILED
        job.message = "所有引擎均失败：" + " | ".join(errors)[-500:]
        self._log(f"[{job.name}] 失败：{job.message}", "ERROR")

    def _post_obsidian(self, paths: list) -> list:
        """v1.1：若设置了 Obsidian 库且开启开关，把成功产出的 .md 额外复制一份进库（纯本地复制）。

        v1.3.1：ai_md 会同时产出图片资产（md 中相对链接引用）；复制 md 时把同任务图片资产也复制到库
        （按资产基础名落盘——若输出目录里因重名被 Runner 加了 `` (1)``，这里还原为基础名；库内已有
        同名同 hash 资产则复用），保证库内 md 的相对链接仍有效。返回值仍只含 md 副本（语义不变）。
        """
        cfg = self._config or {}
        if not cfg.get("obsidian_enabled"):
            return []
        vault = str(cfg.get("obsidian_vault_dir") or "").strip()
        if not vault:
            return []
        vault_dir = Path(vault)
        if not vault_dir.is_dir():
            self._log(f"[Obsidian] 库目录不存在，跳过复制：{vault_dir}", "WARN")
            return []
        sub = str(cfg.get("obsidian_subdir") or "").strip().strip("\\/")
        target_dir = vault_dir / sub if sub else vault_dir
        try:
            target_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            self._log(f"[Obsidian] 无法创建子目录 {target_dir}：{exc}", "WARN")
            return []
        copied = []
        image_assets = []
        for p in paths:
            try:
                ip = Path(p)
                if ip.is_file() and ip.suffix.lower() in _OBSIDIAN_IMAGE_SUFFIXES:
                    image_assets.append(ip)
            except Exception:  # noqa: BLE001
                continue
        for p in paths:
            try:
                p = Path(p)
                if not p.is_file() or p.suffix.lower() != ".md":
                    continue
                dest = self._unique_dest(target_dir, p.name)
                part = target_dir / f".~fmtconv_{uuid.uuid4().hex}.part"
                try:
                    shutil.copyfile(p, part)
                    os.replace(part, dest)
                finally:
                    try:
                        if part.exists():
                            part.unlink()
                    except OSError:
                        pass
                copied.append(dest)
                self._log(f"[Obsidian] 已复制到库：{dest}")
            except Exception as exc:
                self._log(f"[Obsidian] 复制 {p} 失败：{exc}", "WARN")
        if copied and image_assets:
            for asset in image_assets:
                try:
                    base_name = re.sub(r" \(\d+\)(\.[^.]+)$", r"\1", asset.name)
                    target = target_dir / base_name
                    if target.exists():
                        continue   # hash 命名资产内容相同，复用已有文件即可
                    part = target_dir / f".~fmtconv_{uuid.uuid4().hex}.part"
                    try:
                        shutil.copyfile(asset, part)
                        os.replace(part, target)
                    finally:
                        try:
                            if part.exists():
                                part.unlink()
                        except OSError:
                            pass
                    self._log(f"[Obsidian] 已复制图片资源到库：{target}")
                except Exception as exc:  # noqa: BLE001
                    self._log(f"[Obsidian] 复制图片资源 {asset} 失败：{exc}", "WARN")
        return copied

    # ---------- 落盘 ----------
    @staticmethod
    def _unique_dest(out_dir: Path, name: str) -> Path:
        name = Path(name).name or "output"
        dest = out_dir / name
        if not dest.exists():
            return dest
        stem, suffix = Path(name).stem, Path(name).suffix
        i = 1
        while True:
            cand = out_dir / f"{stem} ({i}){suffix}"
            if not cand.exists():
                return cand
            i += 1

    def _install_output(self, produced: Path, out_dir: Path) -> Path:
        """把临时产物原子地放进输出目录；重名自动加 (1)，绝不覆盖。"""
        if produced.is_dir():
            dest = self._unique_dest(out_dir, produced.name)
            shutil.move(str(produced), str(dest))
            return dest
        # 文件：先复制到同目录隐藏 .part，再 os.replace
        part = out_dir / f".~fmtconv_{uuid.uuid4().hex}.part"
        try:
            shutil.copyfile(produced, part)
            for _ in range(20):
                dest = self._unique_dest(out_dir, produced.name)
                try:
                    os.replace(part, dest)
                    return dest
                except FileExistsError:
                    continue
                except PermissionError:
                    raise ConversionError(f"无法写入输出文件 {dest.name}（可能正被其它程序占用）")
            raise ConversionError("无法确定不冲突的输出文件名")
        except ConversionError:
            raise
        except OSError as exc:
            raise ConversionError(f"写入输出文件失败：{exc}")
        finally:
            try:
                if part.exists():
                    part.unlink()
            except OSError:
                pass

    @staticmethod
    def _cleanup_dir(path: Path) -> None:
        try:
            if path.exists():
                shutil.rmtree(path, ignore_errors=True)
        except Exception:
            pass

    def _cleanup_tmp_root(self) -> None:
        root = config_mod.ROOT / "tmp"
        try:
            if root.exists() and not any(root.iterdir()):
                root.rmdir()
        except OSError:
            pass
