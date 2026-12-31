"""老式 Word `.doc` → Markdown 复合适配器。

MarkItDown 0.1.10 的 DocxConverter 只接受 `.docx`，没有 `.doc` 转换器；
LibreOffice 能读 `.doc` 但不直接输出 Markdown。这里把已验证可行的两步串起来：
LibreOffice headless 先把 `.doc` 转成临时 `.docx`，再交给 MarkItDown 生成 md。
最终 md 仍由引擎返回给 Runner，走正常的原子落盘、重名加序号、Obsidian 复制、
日志、取消与超时流程；临时 docx 在本适配器结束时删除（Runner 也会清理 scratch）。
"""
from __future__ import annotations

from pathlib import Path

from engines.base import EngineAdapter, register, ConversionError, CancelledError
from engines.libreoffice import LibreOfficeEngine, _find_soffice, _brief
from engines.markitdown_engine import MarkItDownEngine
from core.job import Job


_LO_MISSING_MESSAGE = (
    "老式 .doc 转 Markdown 需要 LibreOffice 先把 .doc 转成临时 .docx："
    "未找到 LibreOffice（soffice.com）。请安装 LibreOffice，"
    "或在“设置→引擎路径”中指定 soffice 路径。"
)
_MD_MISSING_MESSAGE = (
    "老式 .doc 转 Markdown 需要 MarkItDown 生成 Markdown："
    "未安装或无法导入 MarkItDown。请在项目虚拟环境中安装 markitdown，"
    "或在“设置/自检”中查看依赖状态。"
)


@register
class DocToMarkdownEngine(EngineAdapter):
    """LibreOffice + MarkItDown：仅声明并执行 `.doc` → `.md`。"""

    id = "doc2md"
    name = "LibreOffice + MarkItDown"
    priority = 5  # 老式 .doc→md 专用链，优先于其它通用引擎
    capabilities = {"doc": {"md"}}

    def available(self) -> tuple[bool, str, str]:
        lo = LibreOfficeEngine()
        lo_ok, lo_reason, lo_ver = lo.available()
        if not lo_ok:
            return False, _brief(_LO_MISSING_MESSAGE + (lo_reason or ""), 400), ""
        md = MarkItDownEngine()
        md_ok, md_reason, md_ver = md.available()
        if not md_ok:
            return False, _brief(_MD_MISSING_MESSAGE + (md_reason or ""), 400), ""
        version = "；".join(v for v in (lo_ver, md_ver) if v)
        return True, "", version

    def convert(self, job, ctx) -> list[Path]:
        ctx.check_cancel()
        src = Path(job.src)
        ext = (getattr(job, "ext", "") or src.suffix.lstrip(".")).lower()
        dst = str(job.target or "").lower().lstrip(".")
        if ext != "doc" or dst != "md":
            raise ConversionError(
                "LibreOffice + MarkItDown 仅支持老式 .doc → .md"
                f"（收到 .{ext or '?'} → .{dst or '?'}）。"
            )
        if not src.is_file():
            raise ConversionError(f"源文件不存在或不是文件：{src}")
        # 不只看 available()：可用性判定与实际执行之间可能发生变化。
        if not _find_soffice():
            raise ConversionError(_LO_MISSING_MESSAGE)
        try:
            import markitdown  # noqa: F401
        except Exception as exc:
            raise ConversionError(_MD_MISSING_MESSAGE) from exc

        ctx.log("老式 .doc：先用 LibreOffice 转为临时 .docx，再交给 MarkItDown 生成 Markdown")
        ctx.progress(0.05)
        intermediate: Path | None = None
        try:
            ctx.check_cancel()
            docx_job = Job(
                src=str(src),
                target="docx",
                output_dir=str(ctx.scratch_dir),
                id=getattr(job, "id", ""),
            )
            produced = LibreOfficeEngine().convert(docx_job, ctx) or []
            ctx.check_cancel()
            if not produced:
                raise ConversionError(
                    "LibreOffice 未能生成临时 .docx，无法继续把老式 .doc 转为 Markdown。"
                    "请检查源文件是否损坏或被加密。"
                )
            intermediate = Path(produced[0])
            try:
                ok = intermediate.is_file() and intermediate.stat().st_size > 0
            except OSError:
                ok = False
            if not ok:
                raise ConversionError(
                    "LibreOffice 生成的临时 .docx 不存在或为空，无法继续转换老式 .doc。"
                )

            md_job = Job(
                src=str(intermediate),
                target="md",
                output_dir=str(ctx.scratch_dir),
                id=getattr(job, "id", ""),
            )
            outputs = MarkItDownEngine().convert(md_job, ctx) or []
            ctx.check_cancel()
            if not outputs:
                raise ConversionError("MarkItDown 没有产出 Markdown 文件。")
            return [Path(p) for p in outputs]
        except CancelledError:
            raise
        except ConversionError:
            raise
        except Exception as exc:
            detail = _brief(str(exc), 280) or exc.__class__.__name__
            raise ConversionError(
                _brief(
                    f"LibreOffice + MarkItDown 转换失败：{detail}。"
                    "请确认源文件未损坏或未加密，且 LibreOffice 与 MarkItDown 均已安装。",
                    400,
                )
            ) from exc
        finally:
            # 临时 docx 只用于本次两步转换，无论成功/失败/取消都立即清理。
            if intermediate is not None:
                try:
                    intermediate.unlink(missing_ok=True)
                except OSError:
                    pass
