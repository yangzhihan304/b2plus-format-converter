"""LibreOffice headless 适配器：文档/表格/演示转换，支持演示文稿逐页出图。"""
from __future__ import annotations

import os
import uuid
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


_LO_DEFAULTS = [
    r"C:\Program Files\LibreOffice\program\soffice.com",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.com",
]
_WORD_CAPS = {"pdf", "docx", "odt", "rtf", "txt", "html"}
_CALC_CAPS = {"pdf", "xlsx", "xls", "ods", "csv", "html"}
_IMPRESS_CAPS = {"pdf", "pptx", "odp", "html", "png", "jpg"}

_FILTERS = {
    "pdf": "pdf",
    "docx": "docx:MS Word 2007 XML",
    "odt": "odt",
    "rtf": "rtf",
    "txt": "txt:Text (encoded):UTF8",
    "html": "html",
    "xlsx": "xlsx:Calc MS Excel 2007 XML",
    "xls": "xls:MS Excel 97",
    "ods": "ods",
    "csv": "csv:Text - txt - csv (StarCalc):44,34,76,1",
    "tsv": "csv:Text - txt - csv (StarCalc):9,34,76,1",
    "pptx": "pptx:Impress MS PowerPoint 2007 XML",
    "odp": "odp",
}


def _find_soffice():
    return resolve_exe("soffice", ["soffice.com", "soffice"], _LO_DEFAULTS)


def _brief(text, limit: int) -> str:
    value = " ".join(str(text or "").split())
    if len(value) <= limit:
        return value
    return value[: max(0, limit - 1)].rstrip() + "…"


def _nonempty_file(path: Path) -> bool:
    try:
        return path.is_file() and path.stat().st_size > 0
    except OSError:
        return False


def _unlink_quietly(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


def _locate_product(outdir: Path, stem: str, target_ext: str):
    """在独立输出目录中找本次生成的非空产物，优先匹配完整 stem。"""
    try:
        entries = list(outdir.iterdir())
    except OSError:
        return None
    suffix = "." + target_ext.lower()
    candidates = [
        path
        for path in entries
        if path.suffix.lower() == suffix and _nonempty_file(path)
    ]
    if not candidates:
        return None
    wanted = f"{stem}.{target_ext}".casefold()
    for path in candidates:
        if path.name.casefold() == wanted:
            return path
    try:
        candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    except OSError:
        pass
    return candidates[0]


def _move_product(product: Path, target: Path) -> None:
    _unlink_quietly(target)
    try:
        os.replace(str(product), str(target))
    except OSError as exc:
        raise ConversionError(
            f"无法写入转换结果文件 {target.name}：{_brief(str(exc), 200)}。"
            "请确认临时目录可写且磁盘空间充足。"
        ) from exc
    if not _nonempty_file(target):
        raise ConversionError(
            f"LibreOffice 输出文件为空：{target.name}。请检查源文件是否损坏或被加密。"
        )


@register
class LibreOfficeEngine(EngineAdapter):
    id = "libreoffice"
    name = "LibreOffice"
    priority = 20
    capabilities = {
        **{ext: set(_WORD_CAPS) for ext in ("doc", "docx", "docm", "odt", "rtf", "txt", "html", "htm", "wps")},
        **{ext: set(_CALC_CAPS) for ext in ("xls", "xlsx", "xlsm", "ods", "csv", "tsv")},
        **{ext: set(_IMPRESS_CAPS) for ext in ("ppt", "pptx", "pps", "ppsx", "odp")},
    }

    def available(self) -> tuple[bool, str, str]:
        exe = _find_soffice()
        if not exe or not Path(exe).is_file():
            return (
                False,
                "未找到 LibreOffice（soffice.com）。请安装 LibreOffice，"
                "或在“设置→引擎路径”中指定 soffice 路径。",
                "",
            )
        version = probe_version(exe, ["--version"])
        if not version:
            return (
                False,
                f"LibreOffice 版本探测失败：{_brief(exe, 160)}。"
                "请确认安装完整，或在“设置→引擎路径”中重新指定可执行文件。",
                "",
            )
        return True, "", version

    def convert(self, job, ctx) -> list[Path]:
        ctx.check_cancel()
        src = Path(job.src)
        ext = (getattr(job, "ext", "") or src.suffix.lstrip(".")).lower()
        dst = str(job.target or "").lower().lstrip(".")
        if dst not in self.capabilities.get(ext, set()):
            raise ConversionError(
                f"LibreOffice 不支持将 .{ext or '?'} 转换为 .{dst or '?'}。"
            )
        if not src.is_file():
            raise ConversionError(f"源文件不存在或不是文件：{src}")
        exe = _find_soffice()
        if not exe or not Path(exe).is_file():
            raise ConversionError(
                "未找到 LibreOffice（soffice.com）。请安装 LibreOffice，"
                "或在“设置→引擎路径”中指定 soffice 路径。"
            )
        try:
            src = src.resolve()
        except OSError:
            pass

        out = ctx.temp_out(dst)
        outdir = ctx.scratch_dir / f"_lo_out_{uuid.uuid4().hex[:10]}"
        profile = app_root() / "lo_profile"
        succeeded = False
        cleanup_paths: list[Path] = []
        try:
            ctx.check_cancel()
            try:
                outdir.mkdir(parents=True, exist_ok=True)
                profile.mkdir(parents=True, exist_ok=True)
                profile_uri = profile.resolve().as_uri()
            except Exception as exc:
                raise ConversionError(
                    f"无法准备 LibreOffice 独立配置或临时输出目录：{_brief(str(exc), 220)}。"
                    "请检查项目目录的写入权限。"
                ) from exc

            ctx.progress(0.1)
            wants_image = dst in ("png", "jpg")
            target_ext = "pdf" if wants_image else dst
            filter_spec = "pdf" if wants_image else _FILTERS.get(dst, dst)
            args = [
                exe,
                "--headless",
                "--norestore",
                "--nologo",
                "-env:UserInstallation=" + profile_uri,
                "--convert-to",
                filter_spec,
                "--outdir",
                str(outdir),
                str(src),
            ]
            _rc, stdout, stderr = ctx.run(
                args, cwd=str(ctx.scratch_dir), timeout=ctx.timeout
            )
            ctx.check_cancel()
            ctx.progress(0.55)

            product = _locate_product(outdir, src.stem, target_ext)
            if product is None:
                names: list[str] = []
                try:
                    names = [path.name for path in outdir.iterdir()]
                except OSError:
                    pass
                message = (
                    f"LibreOffice 未生成输出文件（目标格式 {dst.upper()}）。"
                    "请检查源文件是否损坏、被加密，或该转换是否受当前 LibreOffice 组件支持。"
                )
                if names:
                    message += " 临时目录内容：" + _brief("、".join(names), 100) + "。"
                detail = _brief(stderr or stdout, 220)
                if detail:
                    message += " 诊断信息：" + detail
                raise ConversionError(_brief(message, 600))

            if wants_image:
                pdf_temp = ctx.temp_out("pdf", "_lo_source")
                _unlink_quietly(pdf_temp)
                _move_product(product, pdf_temp)
                pages = self._render_pages(pdf_temp, dst, ctx)
                succeeded = True
                return pages

            _unlink_quietly(out)
            cleanup_paths.append(out)
            _move_product(product, out)
            ctx.check_cancel()
            succeeded = True
            ctx.progress(1.0)
            return [out]
        except CancelledError:
            raise
        except ConversionError as exc:
            raise ConversionError(_brief(str(exc), 600)) from exc
        except Exception as exc:
            detail = _brief(str(exc), 300) or exc.__class__.__name__
            message = (
                f"LibreOffice 转换失败：{detail}。"
                "请检查源文件是否损坏或被加密，并确认已安装对应的 LibreOffice 组件。"
            )
            raise ConversionError(_brief(message, 600)) from exc
        finally:
            if not succeeded:
                for path in cleanup_paths:
                    _unlink_quietly(path)

    def _render_pages(self, pdf_path: Path, dst: str, ctx) -> list[Path]:
        try:
            import pymupdf as fitz
        except Exception as first_error:
            try:
                import fitz  # 旧版 PyMuPDF 的兼容导入名
            except Exception as exc:
                raise ConversionError(
                    "未安装或无法导入 PyMuPDF（fitz），无法将演示类文档导出为 "
                    "PNG/JPG。请确认项目虚拟环境已安装 pymupdf。"
                ) from first_error

        try:
            dpi = int(ctx.config.get("pdf_dpi", 150) or 150)
        except (TypeError, ValueError):
            dpi = 150
        dpi = max(36, min(600, dpi))
        try:
            quality = int(ctx.config.get("jpeg_quality", 85) or 85)
        except (TypeError, ValueError):
            quality = 85
        quality = max(1, min(100, quality))

        doc = None
        outputs: list[Path] = []
        ok = False
        try:
            try:
                doc = fitz.open(str(pdf_path))
            except Exception as exc:
                raise ConversionError(
                    f"LibreOffice 生成的 PDF 无法打开：{_brief(str(exc), 200)}。"
                    "请确认源演示文稿没有损坏。"
                ) from exc
            try:
                page_count = int(doc.page_count)
            except Exception:
                page_count = 0
            if page_count <= 0:
                raise ConversionError(
                    "LibreOffice 生成的 PDF 没有页面，无法导出图像。"
                )

            for index in range(page_count):
                ctx.check_cancel()
                out = ctx.temp_out(dst, f"_p{index + 1}")
                _unlink_quietly(out)
                outputs.append(out)
                try:
                    page = doc.load_page(index)
                    pix = page.get_pixmap(dpi=dpi)
                    if dst == "jpg":
                        self._save_jpeg(pix, out, quality, ctx)
                    else:
                        pix.save(str(out))
                except CancelledError:
                    raise
                except ConversionError:
                    raise
                except Exception as exc:
                    raise ConversionError(
                        f"LibreOffice 导出第 {index + 1} 页 {dst.upper()} 失败："
                        f"{_brief(str(exc), 200)}。"
                    ) from exc
                if not _nonempty_file(out):
                    raise ConversionError(
                        f"LibreOffice 导出的第 {index + 1} 页 {dst.upper()} 图像为空。"
                    )
                ctx.progress(0.6 + 0.35 * ((index + 1) / page_count))
                ctx.check_cancel()

            ok = True
            ctx.progress(1.0)
            return outputs
        except CancelledError:
            raise
        except ConversionError as exc:
            raise ConversionError(_brief(str(exc), 600)) from exc
        except Exception as exc:
            detail = _brief(str(exc), 300) or exc.__class__.__name__
            raise ConversionError(
                _brief(
                    f"LibreOffice 生成 {dst.upper()} 图像失败：{detail}。"
                    "请检查源演示文稿以及项目虚拟环境中的 PyMuPDF。",
                    600,
                )
            ) from exc
        finally:
            if doc is not None:
                try:
                    doc.close()
                except Exception:
                    pass
            if not ok:
                for path in outputs:
                    _unlink_quietly(path)

    @staticmethod
    def _save_jpeg(pix, out: Path, quality: int, ctx) -> None:
        first_error = ""
        try:
            # 当前 PyMuPDF 会按 .jpg 后缀选择 JPEG，并支持 jpg_quality。
            pix.save(str(out), jpg_quality=quality)
            if _nonempty_file(out):
                return
            first_error = "直接保存结果为空"
        except Exception as exc:
            first_error = str(exc) or exc.__class__.__name__

        _unlink_quietly(out)
        png_temp = ctx.unique_temp("png", "_jpg")
        try:
            pix.save(str(png_temp))
            try:
                from PIL import Image
            except Exception as exc:
                raise ConversionError(
                    "保存 JPEG 需要 Pillow，或需要支持 jpg_quality 的 PyMuPDF。"
                    "请在项目虚拟环境安装 pillow 后重试。"
                ) from exc
            with Image.open(png_temp) as image:
                image.convert("RGB").save(
                    str(out), format="JPEG", quality=quality
                )
        except ConversionError:
            raise
        except Exception as exc:
            detail = _brief(f"{first_error}；备用保存方式：{exc}", 240)
            raise ConversionError(f"保存 JPEG 失败：{detail}。") from exc
        finally:
            _unlink_quietly(png_temp)
