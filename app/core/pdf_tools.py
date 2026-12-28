"""PDF 完整工具页的纯逻辑（压缩 / 旋转 / 水印 / 加解密 / 提取 / 重排）。

设计约定：
- 不依赖 tkinter，所有操作仅在本机离线执行；
- 输入必须是存在且可解析的 PDF；输出一律先写入目标目录内的临时文件，
  校验通过后再用 ``os.replace`` 原子替换目标文件，异常时不留下半截产物；
- 任何情况下都不允许覆盖源 PDF；
- 对外失败统一抛出 :class:`PdfToolError`，消息为中文；
- 压缩结果 ``ratio`` 定义为 ``dst_size / src_size``（例如 0.42 表示压到原大小的 42%）。

依赖只使用标准库、PyMuPDF（``pymupdf`` / ``fitz``）与 ``pypdf``。
"""
from __future__ import annotations

import contextlib
import math
import os
import re
import tempfile
from collections.abc import Iterable, Iterator
from pathlib import Path
from typing import Any

__all__ = [
    "PdfToolError",
    "compress_pdf",
    "rotate_pdf",
    "add_watermark_pdf",
    "encrypt_pdf",
    "decrypt_pdf",
    "extract_pages",
    "reorder_pages",
    "describe_pdf",
]


class PdfToolError(Exception):
    """PDF 工具失败（消息应为中文、可操作）。"""


_FITZ = None
_FITZ_IMPORT_ERRORS: list[str] = []

_PAGE_SEPARATORS = re.compile(r"[,，;；\s]+")
_DASHES = re.compile(r"\s*[-–—~～−－]\s*")
_ENCRYPT_ALGORITHMS = ("AES-256", "AES-128", "AES-256-R5", "RC4-128", "RC4-40")


# ---------------------------------------------------------------------------
# 第三方库与基础工具
# ---------------------------------------------------------------------------
def _require_fitz():
    """延迟导入 PyMuPDF：新版使用 pymupdf，旧版退回 fitz。"""
    global _FITZ
    if _FITZ is not None:
        return _FITZ
    if not _FITZ_IMPORT_ERRORS:
        try:
            import pymupdf as fitz  # type: ignore[import-not-found]
            _FITZ = fitz
            return _FITZ
        except Exception as exc:  # noqa: BLE001
            _FITZ_IMPORT_ERRORS.append(f"pymupdf: {exc}")
        try:
            import fitz as fitz  # type: ignore[import-not-found,no-redef]
            _FITZ = fitz
            return _FITZ
        except Exception as exc:  # noqa: BLE001
            _FITZ_IMPORT_ERRORS.append(f"fitz: {exc}")
    raise PdfToolError(
        "缺少 PyMuPDF 依赖（无法导入 pymupdf / fitz）。"
        "请在项目专用虚拟环境中安装 PyMuPDF 后重试："
        + "；".join(_FITZ_IMPORT_ERRORS)
    )


def _require_pypdf():
    """延迟导入 pypdf，返回 (PdfReader, PdfWriter)。"""
    try:
        from pypdf import PdfReader, PdfWriter  # type: ignore[import-not-found]
        return PdfReader, PdfWriter
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(
            "缺少 pypdf 依赖（加密 / 解密需要）。"
            "请在项目专用虚拟环境中安装 pypdf 后重试：" + _short(exc)
        ) from exc


def _short(exc: Any, limit: int = 300) -> str:
    text = str(exc).replace("\r", " ").replace("\n", " ").strip()
    if not text:
        return "未知错误"
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path: Path | None) -> None:
    if path is None:
        return
    try:
        Path(path).unlink()
    except OSError:
        pass


def _close_doc(doc: Any) -> None:
    if doc is None:
        return
    try:
        doc.close()
    except Exception:  # noqa: BLE001
        pass


def _as_path(value: Any, what: str) -> Path:
    if value is None:
        raise PdfToolError(f"{what}路径不能为空")
    if isinstance(value, str) and not value.strip():
        raise PdfToolError(f"{what}路径不能为空")
    try:
        return Path(value).expanduser()
    except (TypeError, ValueError) as exc:
        raise PdfToolError(f"{what}路径无效：{value!r}") from exc


def _validate_source(src: Any) -> Path:
    path = _as_path(src, "输入文件")
    if not path.exists():
        raise PdfToolError(f"输入文件不存在：{path}")
    if not path.is_file():
        raise PdfToolError(f"输入路径不是文件：{path}")
    if path.suffix.lower() != ".pdf":
        raise PdfToolError(f"输入不是 PDF 文件（扩展名应为 .pdf）：{path.name}")
    try:
        with path.open("rb") as fh:
            head = fh.read(1024)
    except OSError as exc:
        raise PdfToolError(f"无法读取输入文件：{path}（{_short(exc)}）") from exc
    if b"%PDF-" not in head:
        raise PdfToolError(f"输入不是有效的 PDF 文件（缺少 PDF 文件头）：{path.name}")
    return path


def _same_target(a: Path, b: Path) -> bool:
    try:
        if a.exists() and b.exists() and os.path.samefile(a, b):
            return True
    except OSError:
        pass
    try:
        return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))
    except OSError:
        return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def _validate_destination(src: Path, dst: Any) -> Path:
    dst_path = _as_path(dst, "输出文件")
    if dst_path.suffix.lower() != ".pdf":
        raise PdfToolError(f"输出文件扩展名必须为 .pdf：{dst_path.name}")
    if dst_path.name in ("", ".", ".."):
        raise PdfToolError("输出文件名无效")
    if _same_target(src, dst_path):
        raise PdfToolError("输出文件不能与源文件相同，请换一个输出文件名")
    if dst_path.exists() and dst_path.is_dir():
        raise PdfToolError(f"输出路径是一个文件夹，无法写入 PDF：{dst_path}")
    parent = dst_path.parent
    if not parent.exists():
        raise PdfToolError(f"输出目录不存在：{parent}")
    if not parent.is_dir():
        raise PdfToolError(f"输出目录无效（不是文件夹）：{parent}")
    return dst_path


def _make_temp(dst: Path) -> Path:
    try:
        fd, name = tempfile.mkstemp(
            prefix=f".{dst.stem[:48]}.",
            suffix=".tmp.pdf",
            dir=str(dst.parent),
        )
        os.close(fd)
        return Path(name)
    except OSError as exc:
        raise PdfToolError(f"无法在输出目录创建临时文件：{_short(exc)}") from exc


@contextlib.contextmanager
def _atomic_target(src: Path, dst: Any, label: str) -> Iterator[tuple[Path, Path]]:
    """在与目标相同的目录创建临时 PDF，成功后原子替换目标。"""
    dst_path = _validate_destination(src, dst)
    tmp_path: Path | None = None
    try:
        tmp_path = _make_temp(dst_path)
        yield tmp_path, dst_path
        try:
            size = tmp_path.stat().st_size
        except OSError as exc:
            raise PdfToolError(f"{label}失败：无法读取临时输出文件（{_short(exc)}）") from exc
        if size <= 0:
            raise PdfToolError(f"{label}失败：未生成有效的 PDF 文件")
        try:
            os.replace(tmp_path, dst_path)
        except OSError as exc:
            raise PdfToolError(
                f"{label}失败：无法写入输出文件（{dst_path.name}）：{_short(exc)}"
            ) from exc
        tmp_path = None
    except PdfToolError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"{label}失败：{_short(exc)}") from exc
    finally:
        if tmp_path is not None:
            _unlink(tmp_path)


def _coerce_int(value: Any, label: str) -> int:
    if isinstance(value, bool):
        raise PdfToolError(f"{label}必须是整数")
    if isinstance(value, int):
        return value
    try:
        number = float(str(value).strip())
    except (TypeError, ValueError, OverflowError):
        raise PdfToolError(f"{label}必须是整数") from None
    if not math.isfinite(number) or not number.is_integer():
        raise PdfToolError(f"{label}必须是整数")
    return int(number)


def _coerce_float(value: Any, label: str) -> float:
    if isinstance(value, bool):
        raise PdfToolError(f"{label}必须是数值")
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError):
        raise PdfToolError(f"{label}必须是数值") from None
    if not math.isfinite(number):
        raise PdfToolError(f"{label}必须是有限数值")
    return number


def _normalize_rotation(angle: Any) -> int:
    if isinstance(angle, bool):
        raise PdfToolError("旋转角度必须是 90、180 或 270 度")
    try:
        number = float(angle)
    except (TypeError, ValueError, OverflowError):
        raise PdfToolError("旋转角度必须是 90、180 或 270 度") from None
    if not math.isfinite(number) or not number.is_integer():
        raise PdfToolError("旋转角度必须是 90、180 或 270 度")
    value = int(number)
    if value % 90 != 0 or value % 360 == 0:
        raise PdfToolError("旋转角度必须是 90、180 或 270 度（也支持 -90 等负角度）")
    return value % 360


def _normalize_color(color: Any) -> tuple[float, float, float]:
    try:
        values = tuple(color)
    except TypeError:
        raise PdfToolError("水印颜色必须是 0–1 之间的三个数值") from None
    if len(values) != 3:
        raise PdfToolError("水印颜色必须是 0–1 之间的三个数值")
    result: list[float] = []
    for item in values:
        if isinstance(item, bool):
            raise PdfToolError("水印颜色必须是 0–1 之间的三个数值")
        try:
            number = float(item)
        except (TypeError, ValueError, OverflowError):
            raise PdfToolError("水印颜色必须是 0–1 之间的三个数值") from None
        if not math.isfinite(number) or not (0.0 <= number <= 1.0):
            raise PdfToolError("水印颜色必须是 0–1 之间的三个数值")
        result.append(number)
    return result[0], result[1], result[2]


# ---------------------------------------------------------------------------
# PyMuPDF 打开 / 保存 / 校验
# ---------------------------------------------------------------------------
def _open_doc_for_edit(src: Path):
    fitz = _require_fitz()
    try:
        doc = fitz.open(str(src))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(
            f"无法打开 PDF「{src.name}」：文件可能已损坏或不是有效的 PDF（{_short(exc)}）"
        ) from exc
    try:
        is_pdf = bool(getattr(doc, "is_pdf", True))
    except Exception:  # noqa: BLE001
        is_pdf = True
    if not is_pdf:
        _close_doc(doc)
        raise PdfToolError(f"无法打开 PDF「{src.name}」：文件不是 PDF 格式")
    try:
        needs_pass = bool(getattr(doc, "needs_pass", False))
    except Exception:  # noqa: BLE001
        needs_pass = False
    if needs_pass:
        _close_doc(doc)
        raise PdfToolError(f"PDF 已加密，请先解密后再处理：{src.name}")
    try:
        page_count = int(doc.page_count)
    except Exception:  # noqa: BLE001
        page_count = 0
    if page_count <= 0:
        _close_doc(doc)
        raise PdfToolError(f"PDF 没有任何页面，无法处理：{src.name}")
    return doc


def _save_fitz_doc(doc: Any, path: Path, label: str) -> None:
    try:
        doc.save(
            str(path),
            garbage=4,
            deflate=True,
            deflate_images=True,
            deflate_fonts=True,
        )
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"{label}失败：保存 PDF 时出错（{_short(exc)}）") from exc


def _verify_plain_pdf(path: Path, expected_pages: int, label: str) -> None:
    fitz = _require_fitz()
    try:
        check = fitz.open(str(path))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"{label}失败：生成的 PDF 无法打开（{_short(exc)}）") from exc
    try:
        if bool(getattr(check, "needs_pass", False)):
            raise PdfToolError(f"{label}失败：生成的 PDF 仍然需要密码")
        pages = int(check.page_count)
        if pages != int(expected_pages):
            raise PdfToolError(
                f"{label}失败：输出页数与原稿不一致（{pages} ≠ {expected_pages}）"
            )
    finally:
        _close_doc(check)


# ---------------------------------------------------------------------------
# 页范围/顺序解析
# ---------------------------------------------------------------------------
def _split_spec(spec: Any, what: str) -> list[str]:
    text = str(spec if spec is not None else "").strip()
    if not text:
        raise PdfToolError(f"{what}不能为空")
    # 容忍 "1 - 3" 这种带空格的范围写法，并统一各类连字符。
    text = _DASHES.sub("-", text)
    tokens = [part for part in _PAGE_SEPARATORS.split(text) if part]
    if not tokens:
        raise PdfToolError(f"{what}不能为空")
    return tokens


def _parse_extract_spec(spec: Any, page_count: int) -> list[int]:
    tokens = _split_spec(spec, "页面范围")
    selected: list[int] = []
    seen: set[int] = set()
    for token in tokens:
        range_match = re.fullmatch(r"(\d+)-(\d+)", token)
        if range_match:
            start = int(range_match.group(1))
            end = int(range_match.group(2))
            if start <= 0 or end <= 0:
                raise PdfToolError("页码从 1 开始，不能为 0")
            if start > end:
                raise PdfToolError(f"页码范围「{token}」无效：起始页不能大于结束页")
            numbers = range(start, end + 1)
        elif token.isdigit():
            number = int(token)
            if number <= 0:
                raise PdfToolError("页码从 1 开始，不能为 0")
            numbers = (number,)
        else:
            raise PdfToolError(
                f"无法识别的页面范围「{token}」。请使用页码或「起始-结束」，例如 1,3-5"
            )
        for number in numbers:
            if number < 1 or number > page_count:
                raise PdfToolError(
                    f"页码 {number} 超出范围：PDF 共 {page_count} 页（页码从 1 开始）"
                )
            index = number - 1
            if index not in seen:
                seen.add(index)
                selected.append(index)
    if not selected:
        raise PdfToolError("页面范围中没有有效页码")
    return selected


def _parse_reorder_spec(spec: Any, page_count: int) -> list[int]:
    tokens = _split_spec(spec, "页面顺序")
    order: list[int] = []
    seen: set[int] = set()
    for token in tokens:
        if not token.isdigit():
            raise PdfToolError(
                f"重排页面顺序格式无效：「{token}」。请输入以逗号分隔的页码，例如 3,1,2"
            )
        number = int(token)
        if number < 1 or number > page_count:
            raise PdfToolError(
                f"页码 {number} 超出范围：PDF 共 {page_count} 页（页码从 1 开始）"
            )
        if number in seen:
            raise PdfToolError(f"页面号重复：{number}。每页只能出现一次")
        seen.add(number)
        order.append(number - 1)
    if not order:
        raise PdfToolError("页面顺序不能为空")
    return order


def _normalize_rotation_pages(pages: Any, page_count: int) -> list[int]:
    """返回待旋转页的 0-based 下标；None=全部，支持字符串范围或 1-based 列表。"""
    if pages is None:
        return list(range(page_count))
    if isinstance(pages, str):
        return _parse_extract_spec(pages, page_count)
    if isinstance(pages, bool):
        raise PdfToolError("pages 必须是 1-based 页号列表或页面范围字符串")
    if isinstance(pages, int):
        items: Iterable[Any] = [pages]
    else:
        try:
            items = list(pages)
        except TypeError:
            raise PdfToolError("pages 必须是 1-based 页号列表或页面范围字符串") from None
    selected: list[int] = []
    seen: set[int] = set()
    for item in items:
        number = _coerce_int(item, "页码")
        if number < 1 or number > page_count:
            raise PdfToolError(
                f"页码 {number} 超出范围：PDF 共 {page_count} 页（页码从 1 开始）"
            )
        index = number - 1
        if index not in seen:
            seen.add(index)
            selected.append(index)
    if not selected:
        raise PdfToolError("pages 不能是空列表；如需旋转全部页面请留空（None）")
    return selected


# ---------------------------------------------------------------------------
# 对外操作
# ---------------------------------------------------------------------------
def compress_pdf(
    src: str | os.PathLike[str],
    dst: str | os.PathLike[str],
    *,
    image_dpi: int = 120,
    image_quality: int = 60,
) -> dict:
    """优化 PDF 并返回 ``{'src_size', 'dst_size', 'ratio'}``。

    ``ratio = dst_size / src_size``。图片优化仅尝试处理高于 ``image_dpi`` 的图片，
    不支持或失败的可选优化不会中断保存，最终使用 PyMuPDF 无损压缩重写文件。
    """
    src_path = _validate_source(src)
    dpi = _coerce_int(image_dpi, "图片 DPI")
    if not (36 <= dpi <= 1200):
        raise PdfToolError("图片 DPI 必须在 36–1200 之间")
    quality = _coerce_int(image_quality, "图片质量")
    if not (1 <= quality <= 100):
        raise PdfToolError("图片质量必须在 1–100 之间")
    label = "压缩 PDF"
    with _atomic_target(src_path, dst, label) as (tmp_path, dst_path):
        doc = _open_doc_for_edit(src_path)
        try:
            page_count = int(doc.page_count)
            rewriter = getattr(doc, "rewrite_images", None)
            if callable(rewriter):
                try:
                    # PyMuPDF 2.x 要求 dpi_target < dpi_threshold；只处理高于目标 DPI
                    # 的图片，避免对低清扫描件做无意义放大。
                    rewriter(dpi_threshold=dpi + 1, dpi_target=dpi, quality=quality)
                except Exception:  # noqa: BLE001
                    # 可选优化：当前 PyMuPDF 版本行为不稳定时继续走普通无损优化。
                    pass
            subset_fonts = getattr(doc, "subset_fonts", None)
            if callable(subset_fonts):
                try:
                    subset_fonts()
                except Exception:  # noqa: BLE001
                    pass
            _save_fitz_doc(doc, tmp_path, label)
        finally:
            _close_doc(doc)
        _verify_plain_pdf(tmp_path, page_count, label)

    src_size = int(src_path.stat().st_size)
    dst_size = int(dst_path.stat().st_size)
    ratio = (dst_size / src_size) if src_size > 0 else 0.0
    return {"src_size": src_size, "dst_size": dst_size, "ratio": float(ratio)}


def rotate_pdf(
    src: str | os.PathLike[str],
    dst: str | os.PathLike[str],
    angle: int = 90,
    pages: Iterable[int | str] | str | int | None = None,
) -> None:
    """顺时针旋转指定页（默认全部）；``pages`` 为 1-based 页号，支持范围字符串。"""
    src_path = _validate_source(src)
    normalized = _normalize_rotation(angle)
    label = "旋转 PDF"
    with _atomic_target(src_path, dst, label) as (tmp_path, dst_path):
        doc = _open_doc_for_edit(src_path)
        try:
            page_count = int(doc.page_count)
            targets = _normalize_rotation_pages(pages, page_count)
            for index in targets:
                try:
                    page = doc.load_page(index)
                    page.set_rotation((int(page.rotation) + normalized) % 360)
                except Exception as exc:  # noqa: BLE001
                    raise PdfToolError(
                        f"{label}失败：第 {index + 1} 页旋转失败（{_short(exc)}）"
                    ) from exc
            _save_fitz_doc(doc, tmp_path, label)
        finally:
            _close_doc(doc)
        _verify_plain_pdf(tmp_path, page_count, label)


def add_watermark_pdf(
    src: str | os.PathLike[str],
    dst: str | os.PathLike[str],
    text: str = "内部资料",
    *,
    opacity: float = 0.25,
    fontsize: float = 48,
    color: tuple[float, float, float] = (0.5, 0.5, 0.5),
    diagonal: bool = True,
) -> None:
    """在每页居中叠加文字水印；使用 PyMuPDF 内置 CJK 字体（文字可搜索）。"""
    src_path = _validate_source(src)
    if text is None:
        raise PdfToolError("水印文字不能为空")
    text_value = str(text).replace("\r\n", " ").replace("\r", " ").replace("\n", " ").strip()
    if not text_value:
        raise PdfToolError("水印文字不能为空")
    opacity_value = _coerce_float(opacity, "水印透明度")
    if not (0.05 <= opacity_value <= 1.0):
        raise PdfToolError("水印透明度必须在 0.05–1.0 之间")
    fontsize_value = _coerce_float(fontsize, "水印字号")
    if fontsize_value <= 0:
        raise PdfToolError("水印字号必须大于 0")
    color_value = _normalize_color(color)
    diagonal_value = bool(diagonal)
    label = "添加水印"
    with _atomic_target(src_path, dst, label) as (tmp_path, dst_path):
        fitz = _require_fitz()
        doc = _open_doc_for_edit(src_path)
        try:
            page_count = int(doc.page_count)
            try:
                text_width = fitz.Font("china-s").text_length(
                    text_value, fontsize=fontsize_value
                )
            except Exception:  # noqa: BLE001
                text_width = 0.0
            if not text_width or text_width <= 0:
                # 极少数版本 Font 对象不可用：按字符数估算，仅用于定位。
                text_width = max(1, len(text_value)) * fontsize_value
            for index in range(page_count):
                try:
                    page = doc.load_page(index)
                    rect = page.rect
                    center_x = rect.x0 + rect.width / 2.0
                    center_y = rect.y0 + rect.height / 2.0
                    # PyMuPDF 的中文字形包围盒约为：基线以上 1.0*字号、以下 0.2*字号；
                    # 基线放在中心下方 0.4*字号，可让文字视觉中心落在页面中心。
                    anchor = (
                        center_x - text_width / 2.0,
                        center_y + fontsize_value * 0.4,
                    )
                    kwargs = {
                        "fontname": "china-s",
                        "fontsize": fontsize_value,
                        "color": color_value,
                        "fill_opacity": opacity_value,
                        "overlay": True,
                    }
                    if diagonal_value:
                        page.insert_text(
                            anchor,
                            text_value,
                            morph=(fitz.Point(center_x, center_y), fitz.Matrix(45)),
                            **kwargs,
                        )
                    else:
                        page.insert_text(anchor, text_value, **kwargs)
                except Exception as exc:  # noqa: BLE001
                    raise PdfToolError(
                        f"{label}失败：第 {index + 1} 页写入水印时出错（{_short(exc)}）"
                    ) from exc
            _save_fitz_doc(doc, tmp_path, label)
        finally:
            _close_doc(doc)
        _verify_plain_pdf(tmp_path, page_count, label)


def _open_reader(path: Path):
    PdfReader, _ = _require_pypdf()
    try:
        return PdfReader(str(path))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(
            f"无法打开 PDF「{path.name}」：文件可能已损坏或不是有效的 PDF（{_short(exc)}）"
        ) from exc


def _verify_encrypted_pdf(path: Path, password: str, expected_pages: int, label: str) -> None:
    PdfReader, _ = _require_pypdf()
    try:
        check = PdfReader(str(path))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"{label}失败：生成的加密 PDF 无法打开（{_short(exc)}）") from exc
    if not bool(getattr(check, "is_encrypted", False)):
        raise PdfToolError(f"{label}失败：输出文件未处于加密状态")
    try:
        opened = bool(check.decrypt(password))
    except Exception:  # noqa: BLE001
        opened = False
    if not opened:
        raise PdfToolError(f"{label}失败：输出文件无法用刚设置的密码打开")
    pages = int(len(check.pages))
    if pages != int(expected_pages):
        raise PdfToolError(
            f"{label}失败：输出页数与原稿不一致（{pages} ≠ {expected_pages}）"
        )


def _verify_decrypted_pdf(path: Path, expected_pages: int, label: str) -> None:
    PdfReader, _ = _require_pypdf()
    try:
        check = PdfReader(str(path))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"{label}失败：生成的 PDF 无法打开（{_short(exc)}）") from exc
    if bool(getattr(check, "is_encrypted", False)):
        raise PdfToolError(f"{label}失败：输出文件仍然处于加密状态")
    try:
        pages = int(len(check.pages))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"{label}失败：无法读取输出页数（{_short(exc)}）") from exc
    if pages != int(expected_pages):
        raise PdfToolError(f"{label}失败：输出页数与原稿不一致（{pages} ≠ {expected_pages}）")


def encrypt_pdf(
    src: str | os.PathLike[str],
    dst: str | os.PathLike[str],
    user_password: str,
    owner_password: str | None = None,
    algorithm: str = "AES-256",
) -> None:
    """用 pypdf 加密 PDF；默认 AES-256，owner_password 缺省时等同 user_password。"""
    src_path = _validate_source(src)
    if user_password is None or str(user_password) == "":
        raise PdfToolError("打开密码不能为空")
    user_value = str(user_password)
    owner_value = None if owner_password is None else str(owner_password)
    algorithm_value = str(algorithm or "AES-256").strip().upper()
    if algorithm_value not in _ENCRYPT_ALGORITHMS:
        raise PdfToolError(
            f"不支持的加密算法：{algorithm}。"
            "可选用 AES-256、AES-128、AES-256-R5、RC4-128、RC4-40"
        )
    reader = _open_reader(src_path)
    if bool(getattr(reader, "is_encrypted", False)):
        try:
            can_open = bool(reader.decrypt(""))
        except Exception:  # noqa: BLE001
            can_open = False
        if not can_open:
            raise PdfToolError("源 PDF 已加密，请先解密后再加密")
    try:
        page_count = int(len(reader.pages))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"无法读取 PDF 页数：{src_path.name}（{_short(exc)}）") from exc
    if page_count <= 0:
        raise PdfToolError(f"PDF 没有任何页面，无法加密：{src_path.name}")

    label = "加密 PDF"
    with _atomic_target(src_path, dst, label) as (tmp_path, dst_path):
        _, PdfWriter = _require_pypdf()
        try:
            writer = PdfWriter(clone_from=reader)
            writer.encrypt(
                user_password=user_value,
                owner_password=owner_value,
                algorithm=algorithm_value,
            )
            with tmp_path.open("wb") as fh:
                writer.write(fh)
        except PdfToolError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise PdfToolError(f"{label}失败：{_short(exc)}") from exc
        _verify_encrypted_pdf(tmp_path, user_value, page_count, label)


def decrypt_pdf(
    src: str | os.PathLike[str],
    dst: str | os.PathLike[str],
    password: str,
) -> None:
    """用 pypdf 解密 PDF；密码错误或源文件未加密时抛出固定中文错误。"""
    src_path = _validate_source(src)
    password_value = "" if password is None else str(password)
    label = "解密 PDF"
    reader = _open_reader(src_path)
    if not bool(getattr(reader, "is_encrypted", False)):
        raise PdfToolError("密码错误或文件未加密")
    try:
        result = reader.decrypt(password_value)
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError("密码错误或文件未加密") from exc
    if not result:
        raise PdfToolError("密码错误或文件未加密")
    try:
        page_count = int(len(reader.pages))
    except Exception as exc:  # noqa: BLE001
        raise PdfToolError(f"无法读取 PDF 页数：{src_path.name}（{_short(exc)}）") from exc
    if page_count <= 0:
        raise PdfToolError(f"PDF 没有任何页面，无法解密：{src_path.name}")

    with _atomic_target(src_path, dst, label) as (tmp_path, dst_path):
        _, PdfWriter = _require_pypdf()
        try:
            writer = PdfWriter(clone_from=reader)
            with tmp_path.open("wb") as fh:
                writer.write(fh)
        except PdfToolError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise PdfToolError(f"{label}失败：{_short(exc)}") from exc
        _verify_decrypted_pdf(tmp_path, page_count, label)
        _verify_plain_pdf(tmp_path, page_count, label)


def _copy_selected_pages(
    src_path: Path,
    dst: Any,
    selected: list[int],
    label: str,
) -> None:
    fitz = _require_fitz()
    with _atomic_target(src_path, dst, label) as (tmp_path, _dst_path):
        source = _open_doc_for_edit(src_path)
        new_doc = None
        try:
            try:
                new_doc = fitz.open()
                for index in selected:
                    try:
                        new_doc.insert_pdf(source, from_page=index, to_page=index)
                    except Exception as exc:  # noqa: BLE001
                        raise PdfToolError(
                            f"{label}失败：复制第 {index + 1} 页时出错（{_short(exc)}）"
                        ) from exc
            except PdfToolError:
                raise
            except Exception as exc:  # noqa: BLE001
                raise PdfToolError(f"{label}失败：创建新 PDF 时出错（{_short(exc)}）") from exc
            _save_fitz_doc(new_doc, tmp_path, label)
        finally:
            _close_doc(new_doc)
            _close_doc(source)
        _verify_plain_pdf(tmp_path, len(selected), label)


def extract_pages(
    src: str | os.PathLike[str],
    dst: str | os.PathLike[str],
    page_spec: str = "1-2",
) -> list[int]:
    """按 "1,3-5" 提取页面，去重保序；返回 0-based 实际页序列表。"""
    src_path = _validate_source(src)
    label = "提取页面"
    doc = _open_doc_for_edit(src_path)
    try:
        page_count = int(doc.page_count)
    finally:
        _close_doc(doc)
    selected = _parse_extract_spec(page_spec, page_count)
    _copy_selected_pages(src_path, dst, selected, label)
    return selected


def reorder_pages(
    src: str | os.PathLike[str],
    dst: str | os.PathLike[str],
    order_spec: str = "3,1,2",
) -> list[int]:
    """按给定顺序重排（允许只选部分页，等价于重排并可丢弃未选页）。"""
    src_path = _validate_source(src)
    label = "重排页面"
    doc = _open_doc_for_edit(src_path)
    try:
        page_count = int(doc.page_count)
    finally:
        _close_doc(doc)
    order = _parse_reorder_spec(order_spec, page_count)
    _copy_selected_pages(src_path, dst, order, label)
    return order


def describe_pdf(src: str | os.PathLike[str]) -> dict:
    """返回 ``{'pages': 页数, 'encrypted': 是否加密, 'needs_password': 是否需密码}``。"""
    src_path = _validate_source(src)
    reader = _open_reader(src_path)
    encrypted = bool(getattr(reader, "is_encrypted", False))
    needs_password = False
    pages = 0
    if encrypted:
        try:
            opened = bool(reader.decrypt(""))
        except Exception:  # noqa: BLE001
            opened = False
        if not opened:
            needs_password = True
    if not needs_password:
        try:
            pages = int(len(reader.pages))
        except Exception as exc:  # noqa: BLE001
            raise PdfToolError(f"无法读取 PDF 页数：{src_path.name}（{_short(exc)}）") from exc
    return {"pages": pages, "encrypted": encrypted, "needs_password": needs_password}
