"""PyMuPDF 适配器：PDF → 图片 / 文本 / Markdown、PDF 合并、按页拆分。

能力（capabilities["pdf"]）：
- png / jpg / jpeg：逐页渲染，DPI 取 ctx.config["pdf_dpi"]（默认 150）；JPEG 质量取 "jpeg_quality"
- txt / md：逐页提取文本层；无文本层（扫描件）时报错
- pdf：PDF 合并（target == "pdf" 且 job.extras 非空）。同格式目标不进普通下拉，
       由“合并”开关把其余输入放进 job.extras 触发
- pdf_split：每页拆成一个单页 PDF，返回多个文件（UI 显示为“拆分为多页 PDF”）

约定：只写 ctx.scratch_dir 下的文件；返回的 Path 文件名即最终输出名，
搬运/重名加 (1)/原子落盘由 runner 负责。
"""
from __future__ import annotations

from pathlib import Path

from engines.base import (
    EngineAdapter,
    register,
    ConversionError,
    CancelledError,
    resolve_exe,
    probe_version,
    app_root,
)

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


def _short(exc, limit: int = 300) -> str:
    """把异常压成一行短文本，便于放进中文错误消息。"""
    text = str(exc).replace("\r", " ").replace("\n", " ").strip()
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path) -> None:
    try:
        Path(path).unlink()
    except OSError:
        pass


def _version_of(fitz) -> str:
    for attr in ("__version__", "VersionBind"):
        value = getattr(fitz, attr, "")
        if value:
            return str(value)
    doc = (getattr(fitz, "__doc__", "") or "").strip().splitlines()
    return doc[0].strip() if doc else ""


def _int_config(ctx, key: str, default: int) -> int:
    try:
        value = int(ctx.config.get(key, default))
    except (TypeError, ValueError):
        return default
    return value


@register
class PyMuPDFEngine(EngineAdapter):
    id = "pymupdf"
    name = "PyMuPDF"
    priority = 10
    capabilities = {
        "pdf": {"png", "jpg", "jpeg", "txt", "md", "pdf", "pdf_split"},
    }

    # ---------- 可用性 ----------
    def available(self):
        try:
            fitz = _load_fitz()
        except Exception as exc:  # noqa: BLE001
            return (
                False,
                "未安装 PyMuPDF（无法导入 pymupdf / fitz）。请在项目虚拟环境中安装 pymupdf 后重启程序："
                + _short(exc, 160),
                "",
            )
        return True, "", _version_of(fitz)

    # ---------- 入口 ----------
    def convert(self, job, ctx):
        ctx.check_cancel()
        src = Path(job.src)
        target = (job.target or "").strip().lower().lstrip(".")
        if not src.exists() or not src.is_file():
            raise ConversionError(f"输入文件不存在：{src}")
        if src.suffix.lower() != ".pdf":
            raise ConversionError(f"PyMuPDF 只处理 PDF 文件：{src.name}")
        try:
            fitz = _load_fitz()
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                "PyMuPDF 不可用（无法导入 pymupdf / fitz）：" + _short(exc, 160)
            )
        ctx.progress(0.02)

        if target == "pdf":
            outputs = self._merge(job, ctx, fitz)
        elif target == "pdf_split":
            outputs = self._split(job, ctx, fitz)
        elif target in ("png", "jpg", "jpeg"):
            outputs = self._render(job, ctx, fitz, target)
        elif target in ("txt", "md"):
            outputs = self._to_text(job, ctx, fitz, target)
        else:
            raise ConversionError(f"PyMuPDF 不支持的目标格式：{target or '(未指定)'}")
        ctx.check_cancel()
        ctx.progress(0.99)
        return outputs

    # ---------- 内部：打开 PDF ----------
    @staticmethod
    def _open(fitz, path: Path):
        if not path.exists() or not path.is_file():
            raise ConversionError(f"PDF 文件不存在：{path}")
        try:
            doc = fitz.open(str(path))
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                f"无法打开 PDF {path.name}：文件可能已损坏或不是有效的 PDF（{_short(exc, 160)}）"
            )
        if getattr(doc, "needs_pass", False):
            try:
                doc.close()
            except Exception:  # noqa: BLE001
                pass
            raise ConversionError(f"PDF 已加密（需要密码），无法处理：{path.name}")
        return doc

    @staticmethod
    def _save(doc, out: Path, what: str) -> None:
        try:
            doc.save(str(out), garbage=4, deflate=True)
        except Exception as exc:  # noqa: BLE001
            _unlink(out)
            raise ConversionError(f"保存{what}失败（{out.name}）：{_short(exc, 200)}")
        if not out.exists() or out.stat().st_size == 0:
            _unlink(out)
            raise ConversionError(f"保存{what}失败：未生成有效文件（{out.name}）")

    # ---------- 合并 ----------
    def _merge(self, job, ctx, fitz):
        extras = [Path(str(p)) for p in (job.extras or []) if str(p).strip()]
        if not extras:
            raise ConversionError("PDF 合并至少需要两个 PDF 文件")
        inputs = [Path(job.src)] + extras
        for p in inputs:
            if p.suffix.lower() != ".pdf":
                raise ConversionError(f"PDF 合并只接受 PDF 文件，发现非 PDF 输入：{p.name}")
            if not p.exists() or not p.is_file():
                raise ConversionError(f"PDF 合并的输入文件不存在：{p}")

        out = ctx.temp_out("pdf")
        merged = None
        opened = []
        try:
            merged = fitz.open()  # 新建空文档
            total = len(inputs)
            for i, p in enumerate(inputs):
                ctx.check_cancel()
                ctx.progress(0.02 + 0.9 * i / total)
                src_doc = self._open(fitz, p)
                opened.append(src_doc)
                if src_doc.page_count <= 0:
                    raise ConversionError(f"PDF 没有任何页面，无法合并：{p.name}")
                try:
                    merged.insert_pdf(src_doc)
                except Exception as exc:  # noqa: BLE001
                    raise ConversionError(f"合并 PDF 失败（{p.name}）：{_short(exc, 200)}")
            ctx.check_cancel()
            self._save(merged, out, "合并后的 PDF")
            return [out]
        except Exception:
            _unlink(out)
            raise
        finally:
            if merged is not None:
                try:
                    merged.close()
                except Exception:  # noqa: BLE001
                    pass
            for doc in opened:
                try:
                    doc.close()
                except Exception:  # noqa: BLE001
                    pass

    # ---------- 按页拆分 ----------
    def _split(self, job, ctx, fitz):
        src = Path(job.src)
        doc = self._open(fitz, src)
        outputs = []
        try:
            pages = int(getattr(doc, "page_count", 0) or 0)
            if pages <= 0:
                raise ConversionError(f"PDF 没有任何页面，无法拆分：{src.name}")
            for i in range(pages):
                ctx.check_cancel()
                out = ctx.temp_out("pdf", f"_p{i + 1}")
                part = fitz.open()
                try:
                    part.insert_pdf(doc, from_page=i, to_page=i)
                    self._save(part, out, f"拆分的第 {i + 1} 页")
                except Exception:
                    _unlink(out)
                    raise
                finally:
                    try:
                        part.close()
                    except Exception:  # noqa: BLE001
                        pass
                outputs.append(out)
                ctx.progress(0.02 + 0.96 * (i + 1) / pages)
            if not outputs:
                raise ConversionError(f"PDF 没有任何页面，无法拆分：{src.name}")
            return outputs
        except Exception:
            for p in outputs:
                _unlink(p)
            raise
        finally:
            try:
                doc.close()
            except Exception:  # noqa: BLE001
                pass

    # ---------- 渲染图片 ----------
    def _render(self, job, ctx, fitz, target: str):
        src = Path(job.src)
        dpi = _int_config(ctx, "pdf_dpi", 150)
        if dpi <= 0:
            dpi = 150
        dpi = min(dpi, 2400)
        quality = _int_config(ctx, "jpeg_quality", 85)
        quality = max(1, min(100, quality))
        fmt = "jpeg" if target in ("jpg", "jpeg") else "png"

        doc = self._open(fitz, src)
        outputs = []
        try:
            pages = int(getattr(doc, "page_count", 0) or 0)
            if pages <= 0:
                raise ConversionError(f"PDF 没有任何页面，无法转换为图片：{src.name}")
            for i in range(pages):
                ctx.check_cancel()
                out = ctx.temp_out(target, f"_p{i + 1}")  # 后缀按目标：jpg / jpeg
                try:
                    page = doc.load_page(i)
                    pix = page.get_pixmap(dpi=dpi, alpha=False)
                    if fmt == "jpeg":
                        pix.save(str(out), output="jpeg", jpg_quality=quality)
                    else:
                        pix.save(str(out), output="png")
                except Exception as exc:  # noqa: BLE001
                    _unlink(out)
                    raise ConversionError(
                        f"渲染第 {i + 1} 页失败（{src.name}，共 {pages} 页）：{_short(exc, 200)}"
                    )
                if not out.exists() or out.stat().st_size == 0:
                    _unlink(out)
                    raise ConversionError(f"渲染第 {i + 1} 页失败：未生成图片（{src.name}）")
                outputs.append(out)
                ctx.progress(0.02 + 0.96 * (i + 1) / pages)
            if not outputs:
                raise ConversionError(f"没有生成任何图片：{src.name}")
            return outputs
        except Exception:
            for p in outputs:
                _unlink(p)
            raise
        finally:
            try:
                doc.close()
            except Exception:  # noqa: BLE001
                pass

    # ---------- 提取文本 ----------
    def _to_text(self, job, ctx, fitz, target: str):
        src = Path(job.src)
        doc = self._open(fitz, src)
        try:
            pages = int(getattr(doc, "page_count", 0) or 0)
            if pages <= 0:
                raise ConversionError(f"PDF 没有任何页面，无法提取文本：{src.name}")
            chunks = []
            for i in range(pages):
                ctx.check_cancel()
                try:
                    text = doc.load_page(i).get_text("text") or ""
                except Exception as exc:  # noqa: BLE001
                    raise ConversionError(
                        f"读取第 {i + 1} 页文本失败（{src.name}）：{_short(exc, 200)}"
                    )
                chunks.append(text)
                ctx.progress(0.02 + 0.9 * (i + 1) / pages)
            full = "\n".join(chunks)
            if not full.strip():
                raise ConversionError(
                    "该 PDF 没有可提取的文本层（可能是扫描件，v1.1 将提供 OCR）"
                )
            body = full.rstrip()
            if target == "md":
                out = ctx.temp_out("md")
                content = f"# {job.stem}\n\n{body}\n"
            else:
                out = ctx.temp_out("txt")
                content = body + "\n"
            try:
                out.write_text(content, encoding="utf-8")
            except OSError as exc:
                _unlink(out)
                raise ConversionError(f"写入文本文件失败（{out.name}）：{exc}")
            if not out.exists() or out.stat().st_size == 0:
                _unlink(out)
                raise ConversionError(f"写入文本文件失败：未生成有效文件（{out.name}）")
            return [out]
        finally:
            try:
                doc.close()
            except Exception:  # noqa: BLE001
                pass
