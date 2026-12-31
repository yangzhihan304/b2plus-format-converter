"""MarkItDown 适配器：仅本地文件转 Markdown，不启用插件、LLM、音频或联网功能。"""
from __future__ import annotations

import importlib
import importlib.metadata
import os
from pathlib import Path

from engines.base import (
    EngineAdapter,
    register,
    ConversionError,
    CancelledError,
    resolve_exe,
    probe_version,
)


# 注意：MarkItDown 0.1.10 的 DocxConverter 只接受 .docx，没有 .doc 转换器。
# 老式 .doc → md 由 doc_md_engine.py（LibreOffice 先转临时 docx 再交给 MarkItDown）声明与执行，
# 这里不能再声明 "doc"，否则注册表会把不可用的引擎排进 doc→md 链。
_SOURCE_EXTS = (
    "pdf", "docx", "docm", "pptx", "ppsx", "xlsx", "xls", "xlsm",
    "html", "htm", "csv", "json", "xml", "zip", "epub", "msg",
    "jpg", "jpeg", "png", "webp", "bmp", "tiff", "tif", "txt",
)
_IMAGE_EXTS = {"jpg", "jpeg", "png", "webp", "bmp", "tiff", "tif"}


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
class MarkItDownEngine(EngineAdapter):
    id = "markitdown"
    name = "MarkItDown"
    priority = 10
    capabilities = {ext: {"md"} for ext in _SOURCE_EXTS}

    def available(self) -> tuple[bool, str, str]:
        try:
            importlib.import_module("markitdown")
        except Exception as exc:
            detail = _brief(str(exc), 140) or exc.__class__.__name__
            return (
                False,
                f"未安装或无法导入 MarkItDown（{detail}）。请在项目虚拟环境中安装 "
                "markitdown，或在设置/自检中查看依赖状态。",
                "",
            )
        try:
            version = importlib.metadata.version("markitdown")
        except Exception:
            version = ""
        return True, "", str(version or "")

    def convert(self, job, ctx) -> list[Path]:
        ctx.check_cancel()
        src = Path(job.src)
        ext = (getattr(job, "ext", "") or src.suffix.lstrip(".")).lower()
        dst = str(job.target or "").lower().lstrip(".")
        if dst != "md" or ext not in self.capabilities:
            raise ConversionError(
                f"MarkItDown 仅支持所列文档/图片/数据格式转换为 Markdown（.md），"
                f"不支持 .{ext or '?'} → .{dst or '?'}。"
            )
        if not src.is_file():
            raise ConversionError(f"源文件不存在或不是文件：{src}")

        ctx.progress(0.1)
        out = ctx.temp_out("md")
        _unlink_quietly(out)
        succeeded = False
        try:
            ctx.check_cancel()
            try:
                from markitdown import MarkItDown
            except Exception as exc:
                raise ConversionError(
                    "未安装或无法导入 MarkItDown。请在项目虚拟环境中安装 "
                    "markitdown，或在设置/自检中查看依赖状态。"
                ) from exc

            converter = self._create_converter(MarkItDown)
            ctx.check_cancel()
            result = self._convert_local_file(converter, src, ext)
            ctx.check_cancel()
            text = self._extract_text(result)
            if (not text or not text.strip()) and ext in _IMAGE_EXTS:
                # MarkItDown 的图片路径依赖 exiftool 取元数据 / 云端模型做描述；
                # 本工具不装 exiftool、不启用 AI，这里用 Pillow 本地读取 EXIF 作为兜底（零联网）。
                text = self._exif_markdown(src)
            if not text or not text.strip():
                raise ConversionError(
                    "未从该文件提取到文本内容（可能是扫描件、空文档，或图片没有 EXIF 元数据；"
                    "本工具不做 AI 图片描述）"
                )
            ctx.progress(0.9)
            ctx.check_cancel()

            # 先写到独立临时文件再原子替换，异常时不留半截最终文件。
            tmp = ctx.unique_temp("md", "_write")
            _unlink_quietly(tmp)
            try:
                with open(tmp, "w", encoding="utf-8", newline="\n") as handle:
                    handle.write(text)
                if not _nonempty_file(tmp):
                    raise ConversionError(
                        "MarkItDown 结果写入失败（文件为空）。"
                        "请检查临时目录的空间与写入权限。"
                    )
                try:
                    os.replace(str(tmp), str(out))
                except OSError as exc:
                    raise ConversionError(
                        f"无法写入 Markdown 输出文件 {out.name}："
                        f"{_brief(str(exc), 200)}。"
                        "请检查临时目录的空间与写入权限。"
                    ) from exc
            finally:
                _unlink_quietly(tmp)

            if not _nonempty_file(out):
                raise ConversionError(
                    "MarkItDown 输出的 Markdown 文件为空。"
                    "请检查临时目录的空间与写入权限。"
                )
            succeeded = True
            ctx.progress(1.0)
            return [out]
        except CancelledError:
            raise
        except ConversionError as exc:
            raise ConversionError(_brief(str(exc), 400)) from exc
        except Exception as exc:
            detail = _brief(str(exc), 280) or exc.__class__.__name__
            message = (
                f"MarkItDown 转换失败：{detail}。"
                "请确认文件未损坏或未加密，且已安装该格式所需的依赖。"
            )
            raise ConversionError(_brief(message, 400)) from exc
        finally:
            if not succeeded:
                _unlink_quietly(out)

    @staticmethod
    def _create_converter(converter_cls):
        """按实际构造签名逐级降级；任何情况下都不传入真实的 LLM 客户端。"""
        try:
            return converter_cls(
                enable_plugins=False, llm_client=None, llm_model=None
            )
        except TypeError:
            try:
                return converter_cls(enable_plugins=False)
            except TypeError:
                return converter_cls()

    @staticmethod
    def _convert_local_file(converter, src: Path, ext: str):
        """只用本地文件/本地字节流；绝不把路径字符串传给 md.convert()。"""
        local = getattr(converter, "convert_local", None)
        if callable(local):
            return local(str(src))

        stream = getattr(converter, "convert_stream", None)
        if not callable(stream):
            raise ConversionError(
                "当前 MarkItDown 版本缺少本地文件转换接口"
                "（convert_local / convert_stream）。请升级 markitdown 后重试。"
            )
        with open(src, "rb") as handle:
            try:
                return stream(handle, file_extension="." + ext)
            except TypeError:
                # 兼容不接受 file_extension 的旧版本签名，重试前必须回到文件头。
                handle.seek(0)
                return stream(handle)

    @staticmethod
    def _extract_text(result) -> str:
        if result is None:
            return ""
        for attr in ("text_content", "markdown"):
            try:
                value = getattr(result, attr, None)
            except Exception:
                value = None
            if value is None:
                continue
            text = value if isinstance(value, str) else str(value)
            if text.strip():
                return text
        try:
            text = str(result)
        except Exception:
            return ""
        return text if text.strip() else ""

    @staticmethod
    def _exif_markdown(src: Path) -> str:
        """无 AI 的本地兜底：用 Pillow 读取 EXIF 字段写成 Markdown 表格。"""
        try:
            from PIL import ExifTags, Image
            with Image.open(src) as im:
                exif = im.getexif()
                pairs = []
                seen = set()

                def _add(tag_id, value):
                    name = ExifTags.TAGS.get(tag_id, str(tag_id))
                    if name in seen:
                        return
                    if isinstance(value, bytes):
                        try:
                            value = value.decode("utf-8", errors="replace")
                        except Exception:
                            value = value[:80].hex()
                    text = str(value).replace("|", "\\|").replace("\r", " ").replace("\n", " ")
                    if len(text) > 300:
                        text = text[:300] + "…"
                    if not text.strip():
                        return
                    seen.add(name)
                    pairs.append((name, text))

                for tag_id, value in (exif or {}).items():
                    _add(tag_id, value)
                try:
                    ifd = exif.get_ifd(ExifTags.IFD.Exif)
                    for tag_id, value in (ifd or {}).items():
                        _add(tag_id, value)
                except Exception:
                    pass
                if not pairs:
                    return ""
                lines = [f"# {src.stem} 图片元数据（EXIF，本地读取，无 AI 描述）", "",
                         "| 字段 | 值 |", "|---|---|"]
                lines += [f"| {k} | {v} |" for k, v in pairs]
                return "\n".join(lines) + "\n"
        except Exception:
            return ""
