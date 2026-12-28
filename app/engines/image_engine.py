"""Pillow / img2pdf 适配器：常见图片互转、多图 → 一个 PDF、JPG 压缩。

能力：jpg/jpeg/png/webp/bmp/tif/tiff/gif/ico →
      jpg/jpeg/png/webp/bmp/tif/tiff/gif/ico + pdf（多图合成，job.extras 为其余图片，顺序即页序）
      + compress（JPG 压缩，质量取 ctx.config["jpeg_quality"]，默认 85，尺寸不变）。

说明：
- img2pdf 负责 PDF 无损合成（可嵌入 JPEG 原始码流）；带 alpha/调色板的图先合成到白底 RGB
  再存临时 PNG。img2pdf 未安装或失败时退回 Pillow（全部转 RGB 后 save_all 合成）。
- GIF 等动图非 gif 目标只取首帧；gif → gif 也保存首帧。
- 打不开/损坏的图片抛中文 ConversionError（含文件名）。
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

_IMAGE_EXTS = (
    "jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff", "gif", "ico",
    # v1.1 可选格式：HEIC / HEIF / AVIF（依赖 pillow-heif，仅作源格式读取）
    "heic", "heif", "avif",
)
_IMAGE_TARGETS = {
    "jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff", "gif", "ico", "pdf", "compress",
}
# img2pdf 可直接读取、无损嵌入的容器（其余先转成临时 PNG）
_NATIVE_IMG2PDF = {"jpg", "jpeg", "png", "tif", "tiff"}
_ICO_SIZES = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]


def _short(exc, limit: int = 300) -> str:
    text = str(exc).replace("\r", " ").replace("\n", " ").strip()
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path) -> None:
    try:
        Path(path).unlink()
    except OSError:
        pass


def _int_config(ctx, key: str, default: int) -> int:
    try:
        value = int(ctx.config.get(key, default))
    except (TypeError, ValueError):
        return default
    return value


def _load_pil():
    """返回 (Image 模块, ImageOps 模块)；失败抛 ImportError。"""
    _register_heif()
    from PIL import Image, ImageOps  # noqa: F401
    return Image, ImageOps


def _register_heif():
    """v1.1：若装了 pillow-heif 则注册 HEIC/HEIF/AVIF 打开器；未装不影响其它格式。"""
    try:
        from pillow_heif import register_heif_opener
        register_heif_opener()
    except Exception:
        pass


def _has_alpha(im) -> bool:
    if im.mode in ("RGBA", "LA", "PA", "RGBa", "La"):
        return True
    if "A" in getattr(im, "getbands", lambda: ())():
        return True
    # P / RGB / L 带 tRNS 透明色
    return "transparency" in getattr(im, "info", {})


def _to_rgb(Image, im):
    """转 RGB：有透明通道时合成到白底（Pillow 的 convert('RGB') 会直接丢 alpha）。"""
    if im.mode == "P" and "transparency" in im.info:
        im = im.convert("RGBA")
    elif im.mode in ("LA", "PA", "RGBa", "La"):
        im = im.convert("RGBA")
    elif im.mode in ("RGB", "L") and "transparency" in im.info:
        im = im.convert("RGBA")
    if im.mode == "RGBA":
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.getchannel("A"))
        return bg
    return im.convert("RGB")


def _open_image(Image, path: Path):
    if not path.exists() or not path.is_file():
        raise ConversionError(f"输入图片不存在：{path}")
    try:
        im = Image.open(str(path))
        im.load()  # 立即解码，损坏文件在这里报错（动图只解码首帧）
        return im
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(
            f"无法打开图片 {path.name}：文件可能已损坏或格式不受支持（{_short(exc, 160)}）"
        )


@register
class ImageEngine(EngineAdapter):
    id = "image"
    name = "Pillow / img2pdf"
    priority = 10
    capabilities = {ext: set(_IMAGE_TARGETS) for ext in _IMAGE_EXTS}

    # ---------- 可用性 ----------
    def available(self):
        try:
            import PIL
            from PIL import Image, ImageOps  # noqa: F401
        except Exception as exc:  # noqa: BLE001
            return False, "未安装 Pillow（无法导入 PIL）。请在项目虚拟环境中安装 Pillow 后重启程序：" + _short(exc, 160), ""
        version = f"Pillow {getattr(PIL, '__version__', '')}".strip()
        try:
            import pillow_heif
            version += f" / pillow-heif {getattr(pillow_heif, '__version__', '')}".strip()
        except Exception:
            version += " / pillow-heif 未安装（HEIC/AVIF 不可用）"
        try:
            import img2pdf
            iv = getattr(img2pdf, "__version__", "")
            version += f" / img2pdf {iv}".rstrip()
        except Exception:  # noqa: BLE001
            # img2pdf 缺失不阻塞：PDF 合成会退回 Pillow
            version += " / img2pdf 未安装（PDF 改用 Pillow 合成）"
        return True, "", version

    # ---------- 入口 ----------
    def convert(self, job, ctx):
        ctx.check_cancel()
        target = (job.target or "").strip().lower().lstrip(".")
        src = Path(job.src)
        try:
            Image, ImageOps = _load_pil()
        except Exception as exc:  # noqa: BLE001
            raise ConversionError("Pillow 不可用（无法导入 PIL）：" + _short(exc, 160))
        if target == "pdf":
            return self._to_pdf(job, ctx, Image, ImageOps)
        if target == "compress":
            return self._compress(job, ctx, Image, ImageOps)
        if target in ("jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff", "gif", "ico"):
            return self._convert_single(job, ctx, Image, ImageOps, target)
        raise ConversionError(f"图片引擎不支持的目标格式：{target or '(未指定)'}")

    # ---------- 单图转换 ----------
    def _convert_single(self, job, ctx, Image, ImageOps, target: str):
        src = Path(job.src)
        out = ctx.temp_out(target)
        quality = max(1, min(100, _int_config(ctx, "jpeg_quality", 85)))
        ctx.progress(0.1)
        im = _open_image(Image, src)
        try:
            im = ImageOps.exif_transpose(im)
            ctx.check_cancel()
            if target in ("jpg", "jpeg"):
                out_im = _to_rgb(Image, im)
                out_im.save(str(out), "JPEG", quality=quality, optimize=True)
            elif target == "png":
                if im.mode == "P":
                    out_im = im.convert("RGBA")
                elif im.mode not in ("1", "L", "LA", "RGB", "RGBA", "I", "I;16"):
                    out_im = im.convert("RGBA")
                else:
                    out_im = im
                out_im.save(str(out), "PNG", optimize=True)
            elif target == "webp":
                if _has_alpha(im):
                    out_im = im.convert("RGBA")
                elif im.mode == "RGB":
                    out_im = im
                else:
                    out_im = _to_rgb(Image, im)
                out_im.save(str(out), "WEBP", quality=85)
            elif target == "bmp":
                out_im = _to_rgb(Image, im)
                out_im.save(str(out), "BMP")
            elif target in ("tif", "tiff"):
                if im.mode == "P" and "transparency" in im.info:
                    out_im = im.convert("RGBA")
                elif im.mode in ("1", "L", "LA", "P", "RGB", "RGBA", "CMYK", "YCbCr", "I", "I;16", "F"):
                    out_im = im
                else:
                    out_im = im.convert("RGBA")
                out_im.save(str(out), "TIFF")
            elif target == "ico":
                if _has_alpha(im):
                    out_im = im.convert("RGBA")
                elif im.mode == "RGB":
                    out_im = im
                else:
                    out_im = _to_rgb(Image, im)
                try:
                    out_im.save(str(out), format="ICO", sizes=_ICO_SIZES)
                except Exception:  # noqa: BLE001  例如源图过小/模式受限，退回默认尺寸
                    _unlink(out)
                    out_im.save(str(out), format="ICO")
            elif target == "gif":
                # 只保存首帧
                if im.mode == "P":
                    out_im = im
                elif _has_alpha(im):
                    out_im = im.convert("RGBA")
                else:
                    out_im = _to_rgb(Image, im)
                out_im.save(str(out), "GIF")
            else:  # pragma: no cover - convert() 已校验
                raise ConversionError(f"不支持的图片目标格式：{target}")
        except ConversionError:
            _unlink(out)
            raise
        except Exception as exc:  # noqa: BLE001
            _unlink(out)
            raise ConversionError(f"图片转换失败（{src.name} → {target}）：{_short(exc, 200)}")
        finally:
            try:
                im.close()
            except Exception:  # noqa: BLE001
                pass
        if not out.exists() or out.stat().st_size == 0:
            _unlink(out)
            raise ConversionError(f"图片转换失败：未生成有效文件（{src.name} → {target}）")
        ctx.progress(0.99)
        return [out]

    # ---------- 压缩为 JPG ----------
    def _compress(self, job, ctx, Image, ImageOps):
        src = Path(job.src)
        out = ctx.temp_out("jpg", "_compressed")
        quality = max(1, min(100, _int_config(ctx, "jpeg_quality", 85)))
        ctx.progress(0.1)
        im = _open_image(Image, src)
        try:
            im = ImageOps.exif_transpose(im)
            ctx.check_cancel()
            rgb = _to_rgb(Image, im)
            rgb.save(str(out), "JPEG", quality=quality, optimize=True)
        except ConversionError:
            _unlink(out)
            raise
        except Exception as exc:  # noqa: BLE001
            _unlink(out)
            raise ConversionError(f"图片压缩失败（{src.name}）：{_short(exc, 200)}")
        finally:
            try:
                im.close()
            except Exception:  # noqa: BLE001
                pass
        if not out.exists() or out.stat().st_size == 0:
            _unlink(out)
            raise ConversionError(f"图片压缩失败：未生成有效文件（{src.name}）")
        ctx.progress(0.99)
        return [out]

    # ---------- 多图 → PDF ----------
    def _to_pdf(self, job, ctx, Image, ImageOps):
        inputs = [Path(job.src)] + [Path(str(p)) for p in (job.extras or []) if str(p).strip()]
        out = ctx.temp_out("pdf")
        total = len(inputs)
        ctx.check_cancel()
        ctx.log(f"合成 PDF：{total} 张图片（顺序即页序）")

        # 1) 准备 img2pdf 输入：无 alpha 的常见容器直接传原路径（无损嵌入），
        #    带 alpha / 调色板 / 其它容器先合成白底 RGB 并另存临时 PNG。
        prepared = []
        for i, p in enumerate(inputs):
            ctx.check_cancel()
            ctx.progress(0.02 + 0.5 * i / total)
            im = _open_image(Image, p)
            try:
                im = ImageOps.exif_transpose(im)
                ext = p.suffix.lower().lstrip(".")
                direct = (
                    not _has_alpha(im)
                    and im.mode in ("RGB", "L", "CMYK")
                    and ext in _NATIVE_IMG2PDF
                )
                if direct:
                    prepared.append(str(p))
                else:
                    flat = _to_rgb(Image, im)
                    tmp = ctx.unique_temp("png")
                    flat.save(str(tmp), "PNG")
                    prepared.append(str(tmp))
                    try:
                        flat.close()
                    except Exception:  # noqa: BLE001
                        pass
            except ConversionError:
                raise
            except Exception as exc:  # noqa: BLE001
                raise ConversionError(f"准备图片失败（{p.name}）：{_short(exc, 200)}")
            finally:
                try:
                    im.close()
                except Exception:  # noqa: BLE001
                    pass

        ctx.check_cancel()
        ctx.progress(0.6)

        # 2) 优先 img2pdf
        reason = ""
        try:
            import img2pdf
        except Exception as exc:  # noqa: BLE001
            img2pdf = None
            reason = f"img2pdf 不可用（{_short(exc, 120)}）"
            ctx.log(f"{reason}，改用 Pillow 合成 PDF")
        if img2pdf is not None:
            try:
                with open(out, "wb") as fh:
                    img2pdf.convert(prepared, outputstream=fh)
                if not out.exists() or out.stat().st_size == 0:
                    raise ConversionError("img2pdf 未生成有效 PDF")
                ctx.progress(0.99)
                return [out]
            except Exception as exc:  # noqa: BLE001
                _unlink(out)
                reason = _short(exc, 200)
                ctx.log(f"img2pdf 合成 PDF 失败，改用 Pillow：{reason}")

        # 3) 退回 Pillow（全部转 RGB 后 save_all）
        try:
            self._pdf_via_pillow(ctx, Image, ImageOps, inputs, out)
        except ConversionError as exc:
            _unlink(out)
            raise ConversionError(f"多图合成 PDF 失败：{_short(exc, 300)}（img2pdf：{_short(reason, 200)}）")
        except Exception as exc:  # noqa: BLE001
            _unlink(out)
            raise ConversionError(
                f"多图合成 PDF 失败（Pillow）：{_short(exc, 200)}（img2pdf：{_short(reason, 150)}）"
            )
        if not out.exists() or out.stat().st_size == 0:
            _unlink(out)
            raise ConversionError("多图合成 PDF 失败：未生成有效文件")
        ctx.progress(0.99)
        return [out]

    def _pdf_via_pillow(self, ctx, Image, ImageOps, inputs, out: Path):
        images = []
        opened = []
        try:
            total = len(inputs)
            for i, p in enumerate(inputs):
                ctx.check_cancel()
                ctx.progress(0.62 + 0.3 * i / total)
                src_im = _open_image(Image, p)
                opened.append(src_im)
                im = ImageOps.exif_transpose(src_im)
                if im is not src_im:
                    opened.append(im)
                rgb = _to_rgb(Image, im)
                if rgb is not im:
                    opened.append(rgb)
                images.append(rgb)
            ctx.check_cancel()
            first = images[0]
            rest = images[1:]
            try:
                first.save(
                    str(out), "PDF", save_all=True, append_images=rest, resolution=96.0
                )
            except Exception as exc:  # noqa: BLE001
                _unlink(out)
                raise ConversionError(f"Pillow 写 PDF 失败（{out.name}）：{_short(exc, 200)}")
        finally:
            for img in opened:
                try:
                    img.close()
                except Exception:  # noqa: BLE001
                    pass
