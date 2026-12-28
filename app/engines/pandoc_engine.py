"""Pandoc 适配器：Markdown/HTML/EPUB/TXT 转换；Markdown→PDF 经临时 DOCX 与 LibreOffice。"""
from __future__ import annotations

import os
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


_PANDOC_DEFAULTS = [r"E:\Pandoc\pandoc.exe"]
_LO_DEFAULTS = [
    r"C:\Program Files\LibreOffice\program\soffice.com",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.com",
]
_MARKDOWN_EXTS = {"md", "markdown", "markdn", "mdown"}
_MARKDOWN_CAPS = {"docx", "html", "epub", "pdf", "odt", "rtf"}


def _find_pandoc():
    return resolve_exe("pandoc", ["pandoc", "pandoc.exe"], _PANDOC_DEFAULTS)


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


@register
class PandocEngine(EngineAdapter):
    id = "pandoc"
    name = "Pandoc"
    priority = 10
    capabilities = {
        **{ext: set(_MARKDOWN_CAPS) for ext in _MARKDOWN_EXTS},
        "html": {"docx", "md", "markdown", "epub"},
        "htm": {"docx", "md", "markdown", "epub"},
        "epub": {"md", "markdown", "docx", "html"},
        "txt": {"docx", "html", "md"},
    }

    def available(self) -> tuple[bool, str, str]:
        exe = _find_pandoc()
        if not exe or not Path(exe).is_file():
            return (
                False,
                "未找到 Pandoc。请安装 Pandoc，或在“设置→引擎路径”中指定 "
                "pandoc 可执行文件。",
                "",
            )
        version = probe_version(exe, ["--version"])
        if not version:
            return (
                False,
                f"Pandoc 版本探测失败：{_brief(exe, 160)}。"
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
                f"Pandoc 不支持将 .{ext or '?'} 转换为 .{dst or '?'}。"
            )
        if not src.is_file():
            raise ConversionError(f"源文件不存在或不是文件：{src}")
        exe = _find_pandoc()
        if not exe or not Path(exe).is_file():
            raise ConversionError(
                "未找到 Pandoc。请安装 Pandoc，或在“设置→引擎路径”中指定 "
                "pandoc 可执行文件。"
            )
        scratch = Path(ctx.scratch_dir)
        try:
            scratch.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise ConversionError(
                f"无法准备 Pandoc 临时目录：{_brief(str(exc), 220)}。"
            ) from exc

        if dst == "pdf":
            return self._convert_markdown_to_pdf(exe, src, ctx)

        out = ctx.temp_out(dst)
        succeeded = False
        try:
            _unlink_quietly(out)
            ctx.progress(0.1)
            args = [exe, str(src), "-o", str(out)]
            if dst == "html":
                args.append("--standalone")
            ctx.run(args, cwd=str(scratch), timeout=ctx.timeout)
            ctx.progress(0.9)
            ctx.check_cancel()
            if not _nonempty_file(out):
                stdout_hint = " 请检查源文件是否为空，或输出目录是否可写。"
                raise ConversionError(
                    "Pandoc 未生成输出文件（目标格式 "
                    + dst.upper()
                    + "）。"
                    + stdout_hint
                )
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
                f"Pandoc 转换失败：{detail}。"
                "请检查源文件是否损坏、编码是否受支持，或改用其它引擎。"
            )
            raise ConversionError(_brief(message, 600)) from exc
        finally:
            if not succeeded:
                _unlink_quietly(out)

    def _convert_markdown_to_pdf(self, exe: str, src: Path, ctx) -> list[Path]:
        """Pandoc→DOCX→LibreOffice→PDF，不依赖 LaTeX。"""
        ctx.check_cancel()
        lo = _find_soffice()
        if not lo or not Path(lo).is_file():
            raise ConversionError("未找到 LibreOffice，无法把 Markdown 经 docx 转成 PDF")

        scratch = Path(ctx.scratch_dir)
        out = ctx.temp_out("pdf")
        tmp_docx = ctx.temp_out("docx", "_via_pandoc")
        via_pdf = tmp_docx.with_suffix(".pdf")
        _unlink_quietly(out)
        _unlink_quietly(tmp_docx)
        _unlink_quietly(via_pdf)
        profile = app_root() / "lo_profile"
        succeeded = False
        try:
            try:
                profile.mkdir(parents=True, exist_ok=True)
                profile_uri = profile.resolve().as_uri()
            except Exception as exc:
                raise ConversionError(
                    f"无法准备 LibreOffice 独立配置目录：{_brief(str(exc), 220)}。"
                    "请检查项目目录的写入权限。"
                ) from exc

            ctx.progress(0.1)
            ctx.run(
                [exe, str(src), "-o", str(tmp_docx)],
                cwd=str(scratch),
                timeout=ctx.timeout,
            )
            ctx.check_cancel()
            if not _nonempty_file(tmp_docx):
                raise ConversionError(
                    "Pandoc 未生成临时 DOCX 文件。请检查源 Markdown 是否为空、"
                    "是否损坏，或改用其它引擎。"
                )
            ctx.progress(0.4)

            args = [
                lo,
                "--headless",
                "--norestore",
                "--nologo",
                "-env:UserInstallation=" + profile_uri,
                "--convert-to",
                "pdf",
                "--outdir",
                str(scratch),
                str(tmp_docx),
            ]
            _rc, stdout, stderr = ctx.run(
                args, cwd=str(scratch), timeout=ctx.timeout
            )
            ctx.progress(0.85)
            ctx.check_cancel()
            if not _nonempty_file(via_pdf):
                message = (
                    "LibreOffice 未生成 PDF 文件（临时 DOCX 转 PDF 失败）。"
                    "请检查源 Markdown 的内容，以及 LibreOffice 是否安装完整。"
                )
                detail = _brief(stderr or stdout, 220)
                if detail:
                    message += " 诊断信息：" + detail
                raise ConversionError(_brief(message, 600))

            _unlink_quietly(out)
            try:
                os.replace(str(via_pdf), str(out))
            except OSError as exc:
                raise ConversionError(
                    f"无法写入 PDF 输出文件 {out.name}：{_brief(str(exc), 220)}。"
                    "请确认临时目录可写且磁盘空间充足。"
                ) from exc
            if not _nonempty_file(out):
                raise ConversionError(
                    "LibreOffice 生成的 PDF 为空。请检查源 Markdown 的内容。"
                )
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
                f"Markdown 经 DOCX 转 PDF 失败：{detail}。"
                "请检查源 Markdown 和 LibreOffice 的安装状态。"
            )
            raise ConversionError(_brief(message, 600)) from exc
        finally:
            _unlink_quietly(tmp_docx)
            _unlink_quietly(via_pdf)
            if not succeeded:
                _unlink_quietly(out)
