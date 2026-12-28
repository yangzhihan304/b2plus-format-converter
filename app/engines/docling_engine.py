"""Docling 版面解析适配器（v1.2）：图片 / PDF → 结构化 Markdown（「版面还原」）。

定位：
- 本引擎只声明特殊目标 ``layout_md``（界面标签「版面还原（Markdown）」，由场景
  按钮显式触发），**不声明普通 ``md``**。普通 图片/PDF→Markdown 的既有链路
  （MarkItDown / EXIF→RapidOCR 等）保持不变；只有用户显式选择「版面还原」时才
  走 Docling。目标 token 是 ``layout_md``，输出文件扩展名仍为 ``.md``。

依赖（全部通过子进程调用，不修改任何已安装包）：
- Docling 运行环境：一个独立 venv 里的 python.exe（已安装 docling 2.x）。
  定位顺序：① ``config.json`` 的 ``engine_paths.docling_python``（或顶层
  ``docling_python``，由 ``resolve_exe`` 先查）；② 环境变量
  ``FMT_CONV_DOCLING_PYTHON``；③ 本机默认
项目目录内的可选 ``.venv-docling\\Scripts\\python.exe``（亦可用设置页「Docling Python」或
环境变量 ``FMT_CONV_DOCLING_PYTHON`` 指定任意已安装 docling 的 Python）。
- 实际解析在 ``_docling_worker.py``：在 import docling 之前给 ``torch.load`` 打
  兼容补丁（强制 ``weights_only=False``，见 worker 文档），再用
  ``DocumentConverter().convert(input)`` 解析、``export_to_markdown()`` 导出，
  以 UTF-8 原子写入结果文件。模型为本地模型（用户 HuggingFace 缓存），不强制
  offline；缓存不全时由 Docling 自行尝试补下载。
- 可用性检查（``available()``）只运行 worker 的 ``--check``（超时 60 秒）：只
  import docling 并读版本号，**不加载版面模型、不做转换**，通常数秒内完成。
  失败时返回中文原因（提示检查 engine_paths.docling_python / 环境变量 / 默认路径）。

能力（capabilities）：
- jpg / jpeg / png / webp / bmp / tif / tiff → layout_md（单张图片）
- pdf → layout_md（文本层与扫描页由 Docling 自行识别）

转换流程（convert）：
- 只接受 target == "layout_md"；校验源文件存在与源格式受支持；启动前、结束后
  检查取消（取消 / 超时由 ctx.run 终止子进程并抛 CancelledError / ConversionError）。
- 进度 0.1（启动子进程前）→ 0.9（子进程成功返回）→ 1.0（产物校验通过）。
- 子进程失败或超时统一转成中文 ConversionError 摘要；未生成 / 空文件时抛
  ``ConversionError("Docling 未从该文件解析出内容…")``，让 runner 回退到其它引擎；
  失败时清理半截输出文件。返回 ``[ctx.temp_out("md")]``。

限制：
- Docling 是本地模型：首次运行模型需已缓存或本机可联网下载；缓存缺失且不能联网
  时转换会失败（available() 仍为 True，因为探活不加载模型）。
- 网页 / GitHub 等 UI 截图不是文档页：Docling 只做通用版面解析，不保证还原出
  标题层级或表格（这类内容由「网页/GitHub→Markdown」的源结构路线解决）。
  标题 / 段落 / 管道表格的还原主要针对文档页、扫描件。
- OCR 由本地模型完成，偶有错字（例如“正常”被识别成单字误读），不保证逐字准确。
- 只输出 Markdown；不生成可搜索 PDF，也不做 OCR 后校对、繁简转换或纠错。
- 多帧 TIFF 只按 Docling 对图片的默认处理（通常首帧）；多页扫描件建议用 PDF。
- 不并发：一次转换只起一个子进程；耗时约 8–12 秒/页（CPU，首次数秒额外加载）。
"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

from engines.base import (
    CREATE_NO_WINDOW,
    CancelledError,
    ConversionError,
    EngineAdapter,
    register,
    resolve_exe,
)

_PROBE_TIMEOUT = 60  # available() 探活超时（秒）
_DOCLING_PYTHON_KEY = "docling_python"
_DOCLING_PYTHON_ENV = "FMT_CONV_DOCLING_PYTHON"
_DEFAULT_DOCLING_PYTHON = str(
    Path(__file__).resolve().parent.parent.parent / ".venv-docling" / "Scripts" / "python.exe"
)
_SOURCE_EXTS = ("jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff", "pdf")


def _short(value, limit: int = 300) -> str:
    text = str(value or "").replace("\r", " ").replace("\n", " ").strip()
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path) -> None:
    try:
        Path(path).unlink()
    except OSError:
        pass


def _decode_bytes(data) -> str:
    if data is None:
        return ""
    if isinstance(data, bytes):
        return data.decode("utf-8", errors="replace")
    return str(data)


def _worker_script() -> Path:
    return Path(__file__).resolve().with_name("_docling_worker.py")


def _subprocess_env() -> dict:
    """继承当前环境并强制 UTF-8 标准流；不让外部 PYTHONHOME 干扰指定 venv。

    不设置 HF_HUB_OFFLINE：模型齐全时不会联网，缓存不全时允许 Docling 自行补下载。
    """
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env.pop("PYTHONHOME", None)
    return env


def _missing_env_message(python: str) -> str:
    return (
        f"未找到本地 Docling 环境（Python）：{python}。"
        "请在 config.json 的 engine_paths.docling_python 中指定已安装 docling 的 python.exe，"
        f"或设置环境变量 {_DOCLING_PYTHON_ENV}；本机默认路径为 {_DEFAULT_DOCLING_PYTHON}。"
    )


@register
class DoclingEngine(EngineAdapter):
    id = "docling"
    name = "Docling（版面解析）"
    priority = 15
    # 只声明特殊目标 layout_md：不改动普通 图片/PDF→Markdown（md）的既有引擎链
    capabilities = {ext: {"layout_md"} for ext in _SOURCE_EXTS}

    # ---------- 定位 Docling 解释器 ----------
    @staticmethod
    def _docling_python():
        """优先 config.json → engine_paths.docling_python，其次环境变量，其次本机默认。"""
        env_path = os.environ.get(_DOCLING_PYTHON_ENV, "").strip().strip('"')
        defaults = [p for p in (env_path, _DEFAULT_DOCLING_PYTHON) if p]
        try:
            return resolve_exe(_DOCLING_PYTHON_KEY, (), defaults=defaults)
        except Exception:  # noqa: BLE001  配置读取异常时按 环境变量 → 默认路径 退回
            for candidate in defaults:
                if Path(candidate).is_file():
                    return candidate
            return None

    # ---------- 可用性 ----------
    def available(self):
        python = self._docling_python()
        if not python or not Path(python).is_file():
            return False, _missing_env_message(python or _DEFAULT_DOCLING_PYTHON), ""
        worker = _worker_script()
        if not worker.is_file():
            return (
                False,
                f"Docling 辅助脚本缺失：{worker}。请确认 app/engines/_docling_worker.py 已随程序部署。",
                "",
            )
        try:
            proc = subprocess.run(
                [python, str(worker), "--check"],
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=_PROBE_TIMEOUT,
                env=_subprocess_env(),
                creationflags=CREATE_NO_WINDOW,
            )
        except subprocess.TimeoutExpired:
            return (
                False,
                f"Docling 环境探测超时（超过 {_PROBE_TIMEOUT} 秒）：{python} 未能完成导入 docling。"
                "请检查该环境是否损坏或被安全软件拦截。",
                "",
            )
        except OSError as exc:
            return (
                False,
                f"无法启动 Docling 环境：{python}（{_short(exc, 160)}）。"
                "请检查该路径是否存在以及是否有执行权限。",
                "",
            )
        out = _decode_bytes(proc.stdout)
        err = _decode_bytes(proc.stderr)
        stdout_lines = [line.strip() for line in out.splitlines() if line.strip()]
        ok_line = next((line for line in stdout_lines if line.startswith("OK|")), "")
        if proc.returncode != 0 or not ok_line:
            tail = _short(err or out, 300)
            return (
                False,
                f"Docling 环境不可用：{python} 无法导入 docling"
                f"（{tail or f'退出码 {proc.returncode}'}）。"
                "请确认该环境已安装 docling（2.x），或修改 config.json 的 "
                "engine_paths.docling_python 指向可用环境。",
                "",
            )
        parts = ok_line.split("|")
        version = parts[1].strip() if len(parts) > 1 and parts[1].strip() else "unknown"
        pyver = parts[2].strip() if len(parts) > 2 and parts[2].strip() else ""
        version_text = f"Docling {version}" + (f"（Python {pyver}）" if pyver else "")
        return True, "", version_text

    # ---------- 入口 ----------
    def convert(self, job, ctx):
        ctx.check_cancel()
        src = Path(job.src)
        target = (job.target or "").strip().lower().lstrip(".")
        ext = src.suffix.lower().lstrip(".")
        if not src.exists() or not src.is_file():
            raise ConversionError(f"输入文件不存在：{src}")
        if ext not in self.capabilities:
            raise ConversionError(
                f"Docling 不支持该源格式：{ext or '(无扩展名)'}"
                "（支持图片 jpg/jpeg/png/webp/bmp/tif/tiff 与 pdf）"
            )
        if target != "layout_md":
            raise ConversionError(
                f"Docling（版面解析）只支持目标格式 layout_md（版面还原（Markdown））：{target or '(未指定)'}"
            )

        python = self._docling_python()
        if not python or not Path(python).is_file():
            raise ConversionError(_missing_env_message(python or _DEFAULT_DOCLING_PYTHON))
        worker = _worker_script()
        if not worker.is_file():
            raise ConversionError(
                f"Docling 辅助脚本缺失：{worker}。请确认 app/engines/_docling_worker.py 已随程序部署。"
            )

        out = ctx.temp_out("md")
        part = Path(str(out) + ".part")
        _unlink(out)
        _unlink(part)
        ctx.progress(0.1)
        ctx.log(f"Docling：解析版面 {src.name}")
        ctx.check_cancel()
        env = _subprocess_env()
        succeeded = False
        try:
            try:
                rc, stdout, stderr = ctx.run(
                    [python, str(worker), str(src), str(out)],
                    timeout=ctx.timeout,
                    env=env,
                    check=False,
                )
            except CancelledError:
                raise
            except ConversionError as exc:
                raise ConversionError(f"Docling 解析失败（{src.name}）：{_short(exc, 400)}")
            if rc != 0:
                tail = _short(stderr or stdout, 400)
                raise ConversionError(
                    f"Docling 解析失败（{src.name}）：{tail or f'子进程退出码 {rc}，无错误输出'}"
                )
            ctx.check_cancel()

            try:
                exists = out.is_file()
                size = out.stat().st_size if exists else 0
            except OSError:
                exists, size = False, 0
            if not exists or size <= 0:
                raise ConversionError(
                    "Docling 未从该文件解析出内容（可能是空白页、纯空白图片或模型无法识别的版式）；"
                    "将回退到其它引擎。"
                )
            ctx.progress(0.9)
            succeeded = True
            ctx.progress(1.0)
            return [out]
        finally:
            if not succeeded:
                _unlink(out)
                _unlink(part)
