"""引擎适配器基类与公共工具（契约见 交接/02-实施方案与技术规格.md §3）。

新增引擎：在本目录新建模块，继承 EngineAdapter，用 @register 注册即可。
UI 与注册表会自动发现，无需修改界面代码。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import time
import uuid
from pathlib import Path
from typing import Any, Callable, Iterable, Optional

CREATE_NO_WINDOW = 0x08000000 if sys.platform == "win32" else 0


class ConversionError(Exception):
    """转换失败（消息应为中文、可操作）。"""


class CancelledError(Exception):
    """用户取消。"""


class EngineAdapter:
    """所有引擎适配器的基类。"""

    id: str = ""
    name: str = ""
    priority: int = 100
    # {源扩展名(小写不带点): 可目标扩展名集合}
    capabilities: dict = {}

    def supports(self, src_ext: str, dst_ext: str) -> bool:
        return dst_ext in self.capabilities.get(src_ext, set())

    def available(self) -> tuple[bool, str, str]:
        """返回 (是否可用, 中文原因, 版本文本)。"""
        return True, "", ""

    def convert(self, job, ctx) -> list:
        raise NotImplementedError

    # 给状态页/日志用的显示名
    def __repr__(self) -> str:  # pragma: no cover
        return f"<Engine {self.id}>"


# 引擎类注册表（由 @register 填充）
_REGISTERED: list = []


def register(cls):
    """类装饰器：登记一个 EngineAdapter 子类。"""
    if not getattr(cls, "id", ""):
        raise ValueError("引擎必须声明 id")
    if cls not in _REGISTERED:
        _REGISTERED.append(cls)
    return cls


def registered_classes() -> list:
    return list(_REGISTERED)


# ---------- 可执行文件定位 ----------

def app_root() -> Path:
    # app/engines/base.py -> app/ -> 项目根
    return Path(__file__).resolve().parent.parent.parent


def get_config() -> dict:
    try:
        from core import config as _config
        return _config.load()
    except Exception:
        return {}


def resolve_exe(config_key: str, cmd_names: Iterable[str], defaults: Iterable[str] = ()) -> Optional[str]:
    """先查配置中的 engine_paths[config_key]，再查 PATH，再查常见默认路径。"""
    cfg = get_config()
    override = (cfg.get("engine_paths") or {}).get(config_key) or cfg.get(config_key)
    if override:
        p = str(override).strip().strip('"')
        if p and Path(p).exists():
            return p
    for n in cmd_names:
        w = shutil.which(n)
        if w and Path(w).exists():
            return w
    for d in defaults:
        if d and Path(d).exists():
            return str(d)
    return None


def probe_version(exe: Optional[str], args: Iterable[str], timeout: int = 15) -> str:
    if not exe:
        return ""
    try:
        rc, out, err = run_command([exe, *args], timeout=timeout, check=False)
        text = (out or err or "").strip().splitlines()
        return text[0].strip() if text else ""
    except Exception:
        return ""


# ---------- 子进程执行 ----------

def run_command(
    args: list,
    timeout: Optional[float] = None,
    cancel_event=None,
    cwd: Optional[str] = None,
    env: Optional[dict] = None,
    check: bool = True,
    input_text: Optional[str] = None,
) -> tuple[int, str, str]:
    """运行子进程（参数列表，绝不经过 shell）。支持取消与超时。

    返回 (returncode, stdout, stderr)。check=True 且非 0 退出时抛 ConversionError。
    """
    args = [str(a) for a in args]
    cmdline = " ".join(args)
    hide = {"creationflags": CREATE_NO_WINDOW} if sys.platform == "win32" else {}
    try:
        proc = subprocess.Popen(
            args,
            stdin=subprocess.PIPE if input_text is not None else subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            cwd=cwd,
            env=env,
            **hide,
        )
    except FileNotFoundError:
        raise ConversionError(f"未找到程序：{args[0]}。请确认已安装，或在“设置→引擎路径”中指定。")
    except OSError as exc:
        raise ConversionError(f"无法启动程序 {args[0]}：{exc}")

    start = time.monotonic()
    stdout = stderr = ""
    try:
        while True:
            if cancel_event is not None and cancel_event.is_set():
                _terminate(proc)
                raise CancelledError("用户已取消")
            if timeout is not None and (time.monotonic() - start) > timeout:
                _terminate(proc)
                raise ConversionError(f"处理超时（超过 {int(timeout)} 秒），已终止：{Path(args[0]).name}")
            try:
                out, err = proc.communicate(input=input_text.encode("utf-8") if input_text is not None else None, timeout=0.2)
                stdout = _decode(out)
                stderr = _decode(err)
                break
            except subprocess.TimeoutExpired:
                continue
    finally:
        if proc.poll() is None:
            _terminate(proc)

    rc = proc.returncode if proc.returncode is not None else -1
    if check and rc != 0:
        tail = (stderr or stdout or "").strip()
        if len(tail) > 600:
            tail = tail[-600:]
        raise ConversionError(f"{Path(args[0]).name} 执行失败（退出码 {rc}）：{tail or '无错误输出'}")
    return rc, stdout, stderr


def _decode(data) -> str:
    if data is None:
        return ""
    if isinstance(data, bytes):
        return data.decode("utf-8", errors="replace")
    return data


def _terminate(proc) -> None:
    try:
        proc.terminate()
        try:
            proc.wait(timeout=3)
        except Exception:
            proc.kill()
            proc.wait(timeout=3)
    except Exception:
        pass


# ---------- JobContext ----------

class JobContext:
    """一次转换尝试的上下文，由 runner 创建并传给引擎的 convert(job, ctx)。

    - ctx.scratch_dir : 本任务专属临时目录（任务结束后由 runner 清理）
    - ctx.temp_out(suffix, tag) : 在临时目录里生成“最终文件名”的临时输出路径，
      例如 temp_out('pdf') -> <stem>.pdf；完成后 runner 会把返回的产物移到输出目录。
    - ctx.run(args, ...) : 带取消/超时的子进程调用
    """

    def __init__(
        self,
        job,
        scratch_dir: Path,
        cancel_event,
        log: Optional[Callable[[str], None]] = None,
        progress: Optional[Callable[[float], None]] = None,
        config: Optional[dict] = None,
    ):
        self.job = job
        self.scratch_dir = Path(scratch_dir)
        self.scratch_dir.mkdir(parents=True, exist_ok=True)
        self.cancel_event = cancel_event
        self._log = log or (lambda msg: None)
        self._progress = progress or (lambda v: None)
        self.config = config or {}
        self.timeout = float(self.config.get("timeout_seconds", 1800) or 1800)

    # 取消
    def check_cancel(self) -> None:
        if self.cancel_event is not None and self.cancel_event.is_set():
            raise CancelledError("用户已取消")

    def log(self, message: str) -> None:
        self._log(str(message))

    def progress(self, value: float) -> None:
        try:
            self._progress(max(0.0, min(1.0, float(value))))
        except Exception:
            pass

    # 临时输出路径
    def temp_out(self, suffix: str, tag: str = "") -> Path:
        suffix = str(suffix).lstrip(".")
        stem = self.job.stem or "output"
        return self.scratch_dir / f"{stem}{tag}.{suffix}"

    def unique_temp(self, suffix: str, tag: str = "") -> Path:
        suffix = str(suffix).lstrip(".")
        return self.scratch_dir / f"tmp_{uuid.uuid4().hex[:8]}{tag}.{suffix}"

    def run(self, args: list, timeout: Optional[float] = None, cwd: Optional[str] = None,
            env: Optional[dict] = None, check: bool = True, input_text: Optional[str] = None):
        return run_command(
            args,
            timeout=self.timeout if timeout is None else timeout,
            cancel_event=self.cancel_event,
            cwd=cwd,
            env=env,
            check=check,
            input_text=input_text,
        )


def platform_python() -> str:
    """当前正在运行 app 的解释器（项目 venv）。"""
    return sys.executable
