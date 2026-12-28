"""RapidOCR 本地 OCR 适配器（v1.1）：图片 / 扫描 PDF → txt / md。

依赖（全部本地、不联网、不修改 OCR 环境）：
- OCR 运行环境：一个已安装 ``rapidocr_onnxruntime``（RapidOCR ONNX）的 Python。
  默认使用工作区的 ``视频分析\\.venv-ocr\\Scripts\\python.exe``；
  可在 config.json 的 ``engine_paths.ocr_python``（或顶层 ``ocr_python``）指定其它
  python.exe 覆盖默认路径。引擎只通过子进程（参数列表、不经过 shell）调用它，
  向它传 ``PYTHONIOENCODING=utf-8``，不安装/升级任何包。
- OCR 实际执行在 ``_rapidocr_worker.py`` 里：``RapidOCR()`` 加载随包自带的本地
  ONNX 模型（不下载），``engine(image_path)`` 返回
  ``[[四点框, 文本, 置信度], ...]``（无文字时返回 ``(None, None)``），按返回顺序
  取每条的文本、按行写入 UTF-8 结果文件。
- PDF 源由本模块用 PyMuPDF（``pymupdf``，旧版退回 ``fitz``；项目 venv 自带）
  以约 200 DPI 逐页渲染为 PNG（临时文件只写在 ``ctx.scratch_dir``），再逐页
  交给 OCR 子进程；不读取原 PDF 的文本层，也不生成可搜索 PDF。
- 可用性检查（``available()``）只运行 worker 的 ``--check``：在 30 秒超时内
  ``import rapidocr_onnxruntime`` 并读取版本号，**不初始化模型**，约 1–3 秒；
  失败时返回中文原因（提示确认 ``视频分析\\.venv-ocr`` 存在或配置 ocr_python）。

能力（capabilities）：
- jpg / jpeg / png / bmp / tif / tiff / webp → txt、md（单张图片）
- pdf → txt、md（逐页 OCR，md 用 ``## 第 N 页``、txt 用 ``--- 第 N 页 ---`` 分页）

限制：
- 只输出 txt / md；可搜索 PDF、版面还原、表格结构、手写体增强等不在本适配器范围。
- 不处理图片 EXIF 旋转（非 PDF 图片原样交给 OCR）；低分辨率或纯空白图片会得到
  空结果，此时抛中文 ConversionError。
- 多帧 TIFF 只识别首帧（RapidOCR 用 PIL 打开图片，默认取首帧）；多页扫描请先存为
  多页 PDF 再交给本适配器逐页 OCR。
- 所有页都无文字时抛 ``ConversionError("未识别到文字（图片可能没有文字或分辨率过低）")``。
- 单页 OCR 超时 120 秒、整体不超过 ``ctx.timeout``；每页前后检查取消，取消/超时
  时 ``ctx.run`` 会终止 OCR 子进程。
- OCR 结果不做置信度过滤（保留全部非空文本行），也不做繁简转换或纠错。
"""
from __future__ import annotations

import os
import subprocess
import sys
import time
from pathlib import Path

from engines.base import (
    CREATE_NO_WINDOW,
    CancelledError,
    ConversionError,
    EngineAdapter,
    app_root,
    register,
    resolve_exe,
)

_PAGE_TIMEOUT = 120.0        # 单页 OCR 子进程超时（秒）
_PDF_DPI_DEFAULT = 200       # PDF 渲染 DPI（可用 ctx.config["ocr_pdf_dpi"] 覆盖）
_PROBE_TIMEOUT = 30          # available() 探活超时（秒）
_OCR_PYTHON_KEY = "ocr_python"

# 延迟导入的 PyMuPDF 模块缓存
_FITZ = None


def _load_fitz():
    """延迟导入 PyMuPDF：新版用 `import pymupdf as fitz`，旧版退回 `import fitz`。"""
    global _FITZ
    if _FITZ is not None:
        return _FITZ
    errors = []
    try:
        import pymupdf as fitz  # PyMuPDF >= 1.24 推荐入口
        _FITZ = fitz
        return _FITZ
    except Exception as exc:  # noqa: BLE001
        errors.append(f"pymupdf: {exc}")
    try:
        import fitz  # 旧版入口
        _FITZ = fitz
        return _FITZ
    except Exception as exc:  # noqa: BLE001
        errors.append(f"fitz: {exc}")
    raise ImportError("；".join(errors))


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


def _int_config(ctx, key: str, default: int) -> int:
    try:
        value = int(ctx.config.get(key, default))
    except (TypeError, ValueError):
        return default
    return value


def _default_ocr_python() -> Path:
    """默认 OCR 解释器：优先本机可选 OCR 环境，否则用当前程序所在 venv。

    - 可选环境：环境变量 ``FMT_CONV_OCR_PYTHON``；
    - 兼容旧布局：项目父目录下的 ``视频分析/.venv-ocr/Scripts/python.exe``（存在才用）；
    - 否则用运行本程序的 Python（需已安装 rapidocr_onnxruntime）。
    任何情况下都可用 config.json → engine_paths.ocr_python 覆盖。
    """
    env_path = os.environ.get("FMT_CONV_OCR_PYTHON", "").strip().strip('"')
    if env_path and Path(env_path).is_file():
        return Path(env_path)
    legacy = app_root().parent / "视频分析" / ".venv-ocr" / "Scripts" / "python.exe"
    if legacy.is_file():
        return legacy
    return Path(sys.executable)


def _worker_script() -> Path:
    return Path(__file__).resolve().with_name("_rapidocr_worker.py")


def _subprocess_env() -> dict:
    """继承当前环境并强制 UTF-8 标准流；不让外部 PYTHONHOME 干扰指定 venv。"""
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env.pop("PYTHONHOME", None)
    return env


def _missing_env_message() -> str:
    return (
        f"未找到本地 OCR 环境（Python）：{_default_ocr_python()}。"
        "请在当前 Python 环境安装 rapidocr_onnxruntime（pip install rapidocr_onnxruntime），"
        "或在 config.json 的 engine_paths.ocr_python 中指定包含 rapidocr_onnxruntime 的 python.exe。"
    )


def _build_content(job, target: str, texts: list, is_pdf: bool) -> str:
    """拼装最终文本内容：md 带文档标题与分页标题，txt 用分页分隔线。"""
    stem = job.stem or "output"
    cleaned = [str(t or "").strip() for t in texts]
    if target == "md":
        blocks = [f"# {stem}"]
        if is_pdf:
            for i, text in enumerate(cleaned, 1):
                section = f"## 第 {i} 页"
                if text:
                    section += f"\n\n{text}"
                blocks.append(section)
        else:
            blocks.append(cleaned[0] if cleaned else "")
        return "\n\n".join(blocks) + "\n"
    if is_pdf:
        blocks = []
        for i, text in enumerate(cleaned, 1):
            block = f"--- 第 {i} 页 ---"
            if text:
                block += f"\n\n{text}"
            blocks.append(block)
        return "\n\n".join(blocks) + "\n"
    return (cleaned[0] if cleaned else "") + "\n"


def _write_text_atomic(ctx, out: Path, suffix: str, content: str) -> None:
    """先写临时文件再 os.replace，失败不留半截最终文件。"""
    tmp = ctx.unique_temp(suffix, "_write")
    try:
        tmp.write_text(content, encoding="utf-8", newline="\n")
        os.replace(tmp, out)
    except OSError as exc:
        _unlink(tmp)
        _unlink(out)
        raise ConversionError(f"写入文本文件失败（{out.name}）：{exc}")
    if not out.exists() or out.stat().st_size == 0:
        _unlink(out)
        raise ConversionError(f"写入文本文件失败：未生成有效文件（{out.name}）")


@register
class RapidOCREngine(EngineAdapter):
    id = "rapidocr"
    name = "RapidOCR（本地 OCR）"
    priority = 30
    capabilities = {
        "jpg": {"txt", "md"},
        "jpeg": {"txt", "md"},
        "png": {"txt", "md"},
        "bmp": {"txt", "md"},
        "tif": {"txt", "md"},
        "tiff": {"txt", "md"},
        "webp": {"txt", "md"},
        "pdf": {"txt", "md"},
    }

    # ---------- 定位 OCR 环境 ----------
    @staticmethod
    def _ocr_python():
        """优先 config.json 的 engine_paths.ocr_python，其次工作区默认 .venv-ocr。"""
        default = str(_default_ocr_python())
        try:
            return resolve_exe(_OCR_PYTHON_KEY, (), defaults=[default])
        except Exception:  # noqa: BLE001  配置读取异常时退回默认路径
            return default if Path(default).is_file() else None

    # ---------- 可用性 ----------
    def available(self):
        python = self._ocr_python()
        if not python or not Path(python).is_file():
            return False, _missing_env_message(), ""
        worker = _worker_script()
        if not worker.is_file():
            return (
                False,
                f"本地 OCR 辅助脚本缺失：{worker}。请确认 app/engines/_rapidocr_worker.py 已随程序部署。",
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
                f"本地 OCR 环境探测超时（超过 {_PROBE_TIMEOUT} 秒）：{python} 未能完成导入 rapidocr_onnxruntime。"
                "请检查该环境是否损坏或被安全软件拦截。",
                "",
            )
        except OSError as exc:
            return (
                False,
                f"无法启动本地 OCR 环境：{python}（{_short(exc, 160)}）。请检查该路径是否存在以及是否有执行权限。",
                "",
            )
        out = _decode_bytes(proc.stdout)
        err = _decode_bytes(proc.stderr)
        first = out.strip().splitlines()[0].strip() if out.strip() else ""
        if proc.returncode != 0 or not first.startswith("OK|"):
            tail = _short(err or out, 300)
            return (
                False,
                f"本地 OCR 环境不可用：{python} 无法导入 rapidocr_onnxruntime"
                f"（{tail or f'退出码 {proc.returncode}'}）。"
                "请确认已在该环境安装 rapidocr_onnxruntime（默认使用 视频分析\\.venv-ocr），"
                "或修改 config.json 的 engine_paths.ocr_python 指向可用环境。",
                "",
            )
        parts = first.split("|")
        version = parts[1].strip() if len(parts) > 1 and parts[1].strip() else "unknown"
        pyver = parts[2].strip() if len(parts) > 2 and parts[2].strip() else ""
        version_text = f"RapidOCR {version}" + (f"（Python {pyver}）" if pyver else "")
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
                f"RapidOCR 不支持该源格式：{ext or '(无扩展名)'}"
                "（支持图片 jpg/jpeg/png/bmp/tif/tiff/webp 与 pdf）"
            )
        if target not in ("txt", "md"):
            raise ConversionError(f"RapidOCR 只支持输出 txt 或 md：{target or '(未指定)'}")

        python = self._ocr_python()
        if not python or not Path(python).is_file():
            raise ConversionError(_missing_env_message())
        worker = _worker_script()
        if not worker.is_file():
            raise ConversionError(
                f"本地 OCR 辅助脚本缺失：{worker}。请确认 app/engines/_rapidocr_worker.py 已随程序部署。"
            )

        ctx.progress(0.01)
        started = time.monotonic()
        env = _subprocess_env()
        try:
            if ext == "pdf":
                texts = self._ocr_pdf(ctx, python, worker, src, env, started)
            else:
                ctx.log(f"RapidOCR：识别图片 {src.name}")
                texts = [
                    self._run_worker(
                        ctx, python, worker, src, src.name, env, started, _PAGE_TIMEOUT
                    )
                ]
                ctx.progress(0.98)
            ctx.check_cancel()
            if not any(t.strip() for t in texts):
                raise ConversionError("未识别到文字（图片可能没有文字或分辨率过低）")
            content = _build_content(job, target, texts, is_pdf=(ext == "pdf"))
            out = ctx.temp_out(target)
            _write_text_atomic(ctx, out, target, content)
            ctx.progress(0.99)
            return [out]
        except CancelledError:
            raise

    # ---------- PDF：逐页渲染 + OCR ----------
    def _ocr_pdf(self, ctx, python, worker, src: Path, env: dict, started: float):
        try:
            fitz = _load_fitz()
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                "RapidOCR 处理 PDF 需要 PyMuPDF（pymupdf / fitz），但无法导入：" + _short(exc, 160)
            )
        if not src.exists() or not src.is_file():
            raise ConversionError(f"PDF 文件不存在：{src}")
        try:
            doc = fitz.open(str(src))
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                f"无法打开 PDF {src.name}：文件可能已损坏或不是有效的 PDF（{_short(exc, 160)}）"
            )
        try:
            if getattr(doc, "needs_pass", False):
                raise ConversionError(f"PDF 已加密（需要密码），无法处理：{src.name}")
            pages = int(getattr(doc, "page_count", 0) or 0)
            if pages <= 0:
                raise ConversionError(f"PDF 没有任何页面，无法识别：{src.name}")
            dpi = _int_config(ctx, "ocr_pdf_dpi", _PDF_DPI_DEFAULT)
            if dpi <= 0:
                dpi = _PDF_DPI_DEFAULT
            dpi = min(dpi, 600)
            texts = []
            for i in range(pages):
                ctx.check_cancel()
                ctx.progress(0.02 + 0.96 * i / pages)
                png = ctx.unique_temp("png", f"_ocr_p{i + 1}")
                try:
                    try:
                        pix = doc.load_page(i).get_pixmap(dpi=dpi, alpha=False)
                        pix.save(str(png), output="png")
                    except Exception as exc:  # noqa: BLE001
                        raise ConversionError(
                            f"渲染 PDF 第 {i + 1} 页失败（{src.name}，共 {pages} 页）：{_short(exc, 200)}"
                        )
                    if not png.exists() or png.stat().st_size == 0:
                        raise ConversionError(
                            f"渲染 PDF 第 {i + 1} 页失败：未生成图片（{src.name}）"
                        )
                    label = f"{src.name} 第 {i + 1}/{pages} 页"
                    ctx.log(f"RapidOCR：识别 {src.name} 第 {i + 1}/{pages} 页")
                    texts.append(
                        self._run_worker(
                            ctx, python, worker, png, label, env, started, _PAGE_TIMEOUT
                        )
                    )
                finally:
                    _unlink(png)
                ctx.progress(0.02 + 0.96 * (i + 1) / pages)
            return texts
        finally:
            try:
                doc.close()
            except Exception:  # noqa: BLE001
                pass

    # ---------- 单张图片（或单页渲染图）OCR ----------
    def _run_worker(
        self, ctx, python, worker, image: Path, label: str, env: dict,
        started: float, page_timeout: float,
    ) -> str:
        elapsed = time.monotonic() - started
        remaining = ctx.timeout - elapsed
        if remaining <= 0.5:
            raise ConversionError(
                f"OCR 处理超时（总时长超过 {int(ctx.timeout)} 秒），已终止：{label}"
            )
        timeout = max(0.5, min(page_timeout, remaining))
        ctx.check_cancel()
        result_path = ctx.unique_temp("txt", "_ocr_result")
        try:
            try:
                rc, out, err = ctx.run(
                    [python, str(worker), str(image), str(result_path)],
                    timeout=timeout,
                    env=env,
                    check=False,
                )
            except ConversionError as exc:
                # 超时等由 ctx.run 抛出的中文 ConversionError：补上当前页/图片上下文
                raise ConversionError(f"OCR 识别失败（{label}）：{exc}")
            if rc != 0:
                tail = _short(err or out, 400)
                raise ConversionError(
                    f"RapidOCR 识别失败（{label}）：{tail or f'子进程退出码 {rc}'}。"
                    "请确认本地 OCR 环境可正常运行（默认 视频分析\\.venv-ocr 内已安装 rapidocr_onnxruntime，"
                    "或在 config.json 的 engine_paths.ocr_python 指定可用环境）。"
                )
            if not result_path.exists():
                raise ConversionError(
                    f"OCR 子进程未生成结果文件（{label}）。请确认 OCR 环境工作正常后重试。"
                )
            try:
                return result_path.read_text(encoding="utf-8", errors="replace").strip()
            except OSError as exc:
                raise ConversionError(f"读取 OCR 结果失败（{label}）：{exc}")
        finally:
            _unlink(result_path)
