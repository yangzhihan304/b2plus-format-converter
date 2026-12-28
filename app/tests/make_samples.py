#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""B2+ 验收测试样本生成脚本。

用法（项目 venv）：
    .venv\\Scripts\\python.exe app\\tests\\make_samples.py

只写项目根 samples\\basic\\（每次覆盖重建），不写用户目录、不碰 samples\\out。
依赖：python-docx、openpyxl、python-pptx、PyMuPDF、Pillow、ffmpeg；可选 pandoc、7z。
EPUB（pandoc）、样本.7z（7z）、照片.jpg（Pillow EXIF）生成失败时跳过并记录到 LAST_RUN。

对外接口：
    build_all() -> {key: 绝对路径字符串}   # 每次都重建 samples\\basic
    LAST_RUN = {"paths": {...}, "notes": [...], "skipped": [...]}
    ARCHIVE_FILES                             # 压缩包内文件名 -> 内容（run_tests 复用）
"""
from __future__ import annotations

import json
import math
import random
import shutil
import struct
import subprocess
import sys
import wave
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent.parent
SAMPLES = ROOT / "samples"
BASIC = SAMPLES / "basic"

PANDOC_DEFAULTS = [r"E:\Pandoc\pandoc.exe"]
SEVENZ_DEFAULTS = [r"E:\7-Zip\7z.exe"]

# 压缩包内容（run_tests 校验解压结果时直接引用这里的常量）
ARCHIVE_FILES = {
    "压缩文本一.txt": "压缩包内容一 2026 测试\n",
    "压缩文本二.txt": "压缩包内容二 中文\n",
}

# 照片.jpg 的 EXIF 值（run_tests 在 md 中查找这些标记）
EXIF_MAKE = "TestCamera"
EXIF_MODEL = "B2+ Sample Camera"
EXIF_DATETIME = "2026:12:28 12:00:00"
EXIF_DESCRIPTION = "B2+ acceptance sample"

MD_CONTENT = "\n".join([
    "# 说明",
    "",
    "格式转换测试 2026",
    "",
    "本文件用于验证 Markdown 转换：中文、数字 123 与英文 Hello Markdown。",
    "",
    "## 小节",
    "",
    "- 第一项：中文内容",
    "- 第二项：测试列表",
    "",
])

HTML_CONTENT = "\n".join([
    "<!DOCTYPE html>",
    '<html lang="zh-CN">',
    "<head>",
    '  <meta charset="utf-8">',
    "  <title>说明网页</title>",
    "</head>",
    "<body>",
    "  <h1>网页标题</h1>",
    "  <p>这是一个用于格式转换验收的 HTML 页面，包含中文内容与数字 2026。</p>",
    "  <ul><li>第一项</li><li>第二项</li></ul>",
    "</body>",
    "</html>",
    "",
])

# 简单表格 XML（字段 name/age；data_engine 读成表头 name, age）
XML_CONTENT = "\n".join([
    '<?xml version="1.0" encoding="utf-8"?>',
    "<rows>",
    "  <row><name>张三</name><age>12</age></row>",
    "  <row><name>李四</name><age>34</age></row>",
    "</rows>",
    "",
])

CSV_ROWS = [
    ["姓名", "数值", "城市"],
    ["张三", "12", "北京"],
    ["李四", "34", "上海"],
]

JSON_DATA = [
    {"姓名": "张三", "数值": "12", "城市": "北京"},
    {"姓名": "李四", "数值": "34", "城市": "上海"},
]

CN_SPACE_TXT_CONTENT = "中文空格文件名测试 2026\n第二行：格式转换测试内容。\n"
PACK_SRC_CONTENT = "打包源文件内容 2026 中文测试\n第二行内容\n"

# 最近一次 build_all 的结果（run_tests 读取 notes / skipped）
LAST_RUN = {"paths": {}, "notes": [], "skipped": []}


# --------------------------------------------------------------------------
# 小工具
# --------------------------------------------------------------------------
def _note(msg: str) -> None:
    LAST_RUN["notes"].append(msg)
    print(f"[样本][备注] {msg}", flush=True)


def _skip(msg: str) -> None:
    LAST_RUN["skipped"].append(msg)
    print(f"[样本][跳过] {msg}", flush=True)


def _find_exe(names, defaults=()):
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    for default in defaults:
        if default and Path(default).is_file():
            return default
    return None


def _fitz():
    try:
        import pymupdf as fitz
        return fitz
    except Exception:
        import fitz
        return fitz


def _tail(cp, limit: int = 300) -> str:
    raw = cp.stderr or cp.stdout or b""
    if isinstance(raw, bytes):
        raw = raw.decode("utf-8", "replace")
    text = " ".join(str(raw).split())
    return text[-limit:]


# --------------------------------------------------------------------------
# 文档
# --------------------------------------------------------------------------
def _write_text(path: Path, content: str, encoding: str = "utf-8") -> None:
    path.write_text(content, encoding=encoding, newline="\n")


def _write_csv(path: Path, rows, delimiter: str = ",") -> None:
    import csv
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=delimiter, lineterminator="\r\n")
        writer.writerows(rows)


def _write_json(path: Path) -> None:
    path.write_text(
        json.dumps(JSON_DATA, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )


def _gen_docx(path: Path) -> None:
    from docx import Document
    doc = Document()
    doc.add_heading("测试标题一", level=1)
    doc.add_paragraph("格式转换测试 2026")
    doc.add_paragraph("这是用于验收测试的中文正文，包含数字 123 与英文 English。")
    doc.save(str(path))


def _gen_xlsx(path: Path) -> None:
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.append(["姓名", "数值"])
    ws.append(["张三", 12])
    ws.append(["李四", 34])
    wb.save(str(path))


def _gen_pptx(path: Path) -> None:
    from pptx import Presentation
    prs = Presentation()
    for title in ("幻灯片一", "幻灯片二"):
        slide = prs.slides.add_slide(prs.slide_layouts[1])  # Title and Content
        slide.shapes.title.text = title
        slide.placeholders[1].text = "演示内容"
    prs.save(str(path))


def _insert_pdf_line(page, point, text: str, fontsize: float) -> None:
    """优先用 PyMuPDF 内置简体中文字体；不可用时退回 helv + ASCII 文本。"""
    try:
        page.insert_text(point, text, fontname="china-s", fontsize=fontsize)
        return
    except Exception:
        pass
    ascii_text = text.encode("ascii", "ignore").decode("ascii").strip() or "Test"
    page.insert_text(point, ascii_text, fontname="helv", fontsize=fontsize)


def _gen_pdf(path: Path) -> None:
    fitz = _fitz()
    doc = fitz.open()
    try:
        page = doc.new_page(width=595, height=842)
        _insert_pdf_line(page, (72, 100), "Hello PDF 测试", 24)
        _insert_pdf_line(page, (72, 150), "B2+ 验收样本", 16)
        page = doc.new_page(width=595, height=842)
        page.insert_text((72, 100), "Second page", fontname="helv", fontsize=24)
        doc.save(str(path))
    finally:
        doc.close()
    # 回读确认可提取文字（生成阶段就暴露字体问题）
    check = fitz.open(str(path))
    try:
        text = "".join(check[i].get_text("text") or "" for i in range(check.page_count))
        if "Hello PDF" not in text or "Second page" not in text:
            raise RuntimeError(f"生成的 PDF 文本回读异常：{text[:80]!r}")
    finally:
        check.close()


def _gen_epub(path: Path) -> None:
    """pandoc 说明.md -o 小册子.epub（带 title 元数据避免空标题警告）。"""
    md = path.with_name("说明.md")
    if not md.is_file():
        raise RuntimeError("说明.md 尚未生成，无法生成 epub")
    exe = _find_exe(["pandoc", "pandoc.exe"], PANDOC_DEFAULTS)
    if not exe:
        raise RuntimeError("未找到 pandoc（PATH 或 E:\\Pandoc\\pandoc.exe）")
    if path.exists():
        path.unlink()
    cp = subprocess.run(
        [exe, str(md), "-o", str(path), "--metadata", "title=说明小册子"],
        capture_output=True,
        timeout=120,
        cwd=str(path.parent),
    )
    if cp.returncode != 0 or not path.is_file() or path.stat().st_size == 0:
        try:
            path.unlink(missing_ok=True)
        except OSError:
            pass
        raise RuntimeError(f"pandoc 生成 epub 失败（rc={cp.returncode}）：{_tail(cp)}")


# --------------------------------------------------------------------------
# 图片
# --------------------------------------------------------------------------
def _font(size: int):
    """返回 (font, 字体名)；优先微软雅黑/黑体/宋体，最后 Pillow 默认字体。"""
    from PIL import ImageFont
    candidates = [
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    for candidate in candidates:
        try:
            if Path(candidate).is_file():
                return ImageFont.truetype(candidate, size), Path(candidate).name
        except Exception:
            continue
    try:
        return ImageFont.load_default(), "default"
    except Exception:
        return None, "none"


def _make_card(size, bg, accent, label_cn: str, label_ascii: str):
    """生成一张纯色卡：背景 + 填充矩形 + 描边矩形 + 文字。"""
    from PIL import Image, ImageDraw
    w, h = size
    im = Image.new("RGB", (w, h), bg)
    draw = ImageDraw.Draw(im)
    draw.rectangle([int(w * 0.10), int(h * 0.28), int(w * 0.55), int(h * 0.85)], fill=accent)
    draw.rectangle(
        [int(w * 0.60), int(h * 0.42), int(w * 0.90), int(h * 0.70)],
        outline=(255, 255, 255),
        width=max(2, w // 80),
    )
    font, font_name = _font(max(12, int(min(w, h) * 0.10)))
    if font is not None:
        use_cn = font_name in ("msyh.ttc", "simhei.ttf", "simsun.ttc")
        draw.text((int(w * 0.06), int(h * 0.07)), label_cn if use_cn else label_ascii,
                  fill=(255, 255, 255), font=font)
    return im


def _save_card(path: Path, size, bg, accent, label_cn: str, label_ascii: str, fmt: str, **kwargs) -> None:
    im = _make_card(size, bg, accent, label_cn, label_ascii)
    try:
        im.save(str(path), fmt, **kwargs)
    finally:
        im.close()


def _gen_png1(path: Path) -> None:
    _save_card(path, (240, 160), (46, 134, 222), (243, 156, 18), "图1 240x160", "IMG1 240x160", "PNG")


def _gen_jpg2(path: Path) -> None:
    # 竖图（200x300），与横向的 图1.png 尺寸/方向不同，便于校验多图→PDF 页序
    _save_card(path, (200, 300), (39, 174, 96), (142, 68, 173), "图2 200x300", "IMG2 200x300",
               "JPEG", quality=90)


def _gen_webp3(path: Path) -> None:
    _save_card(path, (220, 140), (230, 126, 34), (41, 128, 185), "图3 WEBP", "IMG3 WEBP",
               "WEBP", quality=85)


def _gen_bmp4(path: Path) -> None:
    _save_card(path, (200, 120), (22, 160, 133), (241, 196, 15), "图4 BMP", "IMG4 BMP", "BMP")


def _gen_gif5(path: Path) -> None:
    _save_card(path, (180, 120), (192, 57, 43), (236, 240, 241), "图5 GIF", "IMG5 GIF", "GIF")


def _gen_tif(path: Path) -> None:
    frame1 = _make_card((160, 100), (52, 73, 94), (241, 196, 15), "图集 第1帧", "TIFF frame 1")
    frame2 = _make_card((160, 100), (142, 68, 173), (46, 204, 113), "图集 第2帧", "TIFF frame 2")
    try:
        frame1.save(str(path), "TIFF", save_all=True, append_images=[frame2])
    finally:
        frame1.close()
        frame2.close()


def _gen_transparent_png(path: Path) -> None:
    from PIL import Image, ImageDraw
    im = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
    draw = ImageDraw.Draw(im)
    draw.ellipse([40, 40, 160, 160], fill=(220, 60, 50, 255))
    draw.rectangle([100, 100, 190, 190], fill=(30, 80, 220, 128))  # 半透明蓝
    try:
        im.save(str(path), "PNG")
    finally:
        im.close()
    # 回读确认 RGBA 与角点透明（验收脚本依赖白底合成校验）
    from PIL import Image as Image2
    with Image2.open(str(path)) as chk:
        chk.load()
        if chk.mode != "RGBA":
            raise RuntimeError(f"透明.png 回读模式为 {chk.mode}，应为 RGBA")
        corner = chk.getpixel((0, 0))
        if not (isinstance(corner, tuple) and len(corner) == 4 and corner[3] == 0):
            raise RuntimeError(f"透明.png 角点不是透明像素：{corner!r}")


def _gen_photo_jpg(path: Path) -> None:
    from PIL import Image
    im = _make_card((320, 240), (41, 128, 185), (231, 76, 60), "照片 EXIF 测试", "Photo EXIF test")
    try:
        exif = Image.Exif()
        exif[0x010F] = EXIF_MAKE
        exif[0x0110] = EXIF_MODEL
        exif[0x0132] = EXIF_DATETIME
        exif[0x010E] = EXIF_DESCRIPTION
        im.save(str(path), "JPEG", quality=92, exif=exif.tobytes())
    finally:
        im.close()
    # 回读确认 EXIF 真正写入
    with Image.open(str(path)) as chk:
        tags = chk.getexif()
        got = str(tags.get(0x010F, ""))
        if got != EXIF_MAKE:
            raise RuntimeError(f"EXIF 回读不一致（Make={got!r}），可能当前 Pillow 不支持写 EXIF")


# --------------------------------------------------------------------------
# 音视频
# --------------------------------------------------------------------------
def _gen_wav(path: Path) -> None:
    sample_rate = 44100
    duration = 1.0
    freq = 440.0
    amp = 12000
    frames = int(sample_rate * duration)
    data = bytearray()
    for i in range(frames):
        value = int(amp * math.sin(2 * math.pi * freq * i / sample_rate))
        data += struct.pack("<h", value)
    with wave.open(str(path), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sample_rate)
        wf.writeframes(bytes(data))


def _gen_video(path: Path, seconds: float, size: str, rate: int, source: str = "testsrc",
               extra_video_args=()) -> None:
    exe = _find_exe(["ffmpeg", "ffmpeg.exe"])
    if not exe:
        raise RuntimeError("未找到 ffmpeg（PATH 中不存在）")
    cmd = [
        exe, "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
        "-f", "lavfi", "-i", f"{source}=size={size}:rate={rate}",
        "-f", "lavfi", "-i", "sine=frequency=440",
        "-t", str(seconds),
        "-c:v", "libx264", *extra_video_args, "-pix_fmt", "yuv420p",
        "-c:a", "aac", "-shortest",
        str(path),
    ]
    cp = subprocess.run(cmd, capture_output=True, timeout=240)
    if cp.returncode != 0 or not path.is_file() or path.stat().st_size == 0:
        try:
            path.unlink(missing_ok=True)
        except OSError:
            pass
        raise RuntimeError(f"ffmpeg 生成失败（rc={cp.returncode}）：{_tail(cp)}")


def _gen_mp4(path: Path) -> None:
    # 规格命令：testsrc 320x240@15 + sine 440Hz，1.5 秒
    _gen_video(path, 1.5, "320x240", 15, source="testsrc")


def _gen_long_mp4(path: Path) -> None:
    # B7 取消测试用：6 秒 640x480@30 的较长样本（testsrc2 画面更复杂，VP9 转码更耗时）
    try:
        _gen_video(path, 6.0, "640x480", 30, source="testsrc2",
                   extra_video_args=("-preset", "veryfast", "-crf", "23"))
    except Exception as exc:
        _note(f"长视频 testsrc2 生成失败，改用 testsrc 重试：{exc}")
        _gen_video(path, 6.0, "640x480", 30, source="testsrc",
                   extra_video_args=("-preset", "veryfast", "-crf", "23"))


# --------------------------------------------------------------------------
# 压缩包
# --------------------------------------------------------------------------
def _write_archive_sources(stage: Path) -> None:
    if stage.exists():
        shutil.rmtree(stage)
    stage.mkdir(parents=True, exist_ok=True)
    for name, content in ARCHIVE_FILES.items():
        (stage / name).write_text(content, encoding="utf-8", newline="\n")


def _gen_zip(path: Path) -> None:
    stage = path.parent / "_stage_zip"
    _write_archive_sources(stage)
    try:
        if path.exists():
            path.unlink()
        with zipfile.ZipFile(str(path), "w", zipfile.ZIP_DEFLATED) as zf:
            for name in ARCHIVE_FILES:
                zf.write(str(stage / name), arcname=name)
        with zipfile.ZipFile(str(path)) as zf:
            names = zf.namelist()
            if sorted(names) != sorted(ARCHIVE_FILES):
                raise RuntimeError(f"zip 回读成员不符：{names}")
    finally:
        shutil.rmtree(stage, ignore_errors=True)


def _gen_7z(path: Path) -> None:
    exe = _find_exe(["7z", "7z.exe", "7za", "7za.exe"], SEVENZ_DEFAULTS)
    if not exe:
        raise RuntimeError("未找到 7z.exe（E:\\7-Zip\\7z.exe 或 PATH）")
    stage = path.parent / "_stage_7z"
    _write_archive_sources(stage)
    try:
        if path.exists():
            path.unlink()
        cp = subprocess.run(
            [exe, "a", "-t7z", "-y", "-bsp0", "-bso0", str(path), "--", *ARCHIVE_FILES.keys()],
            cwd=str(stage),
            capture_output=True,
            timeout=120,
        )
        if cp.returncode != 0 or not path.is_file() or path.stat().st_size == 0:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass
            raise RuntimeError(f"7z a 失败（rc={cp.returncode}）：{_tail(cp)}")
    finally:
        shutil.rmtree(stage, ignore_errors=True)


# --------------------------------------------------------------------------
# 边界样本
# --------------------------------------------------------------------------
def _gen_empty(path: Path) -> None:
    path.write_bytes(b"")


def _gen_broken_docx(path: Path) -> None:
    # 以 ZIP 魔数开头但整体是随机字节：Word / LibreOffice 都识别为损坏的 OOXML 包，
    # 不会像纯文本那样被误当成可打开的文档。
    rng = random.Random(20261228)
    path.write_bytes(b"PK\x03\x04" + rng.randbytes(1024))


# --------------------------------------------------------------------------
# 入口
# --------------------------------------------------------------------------
def build_all() -> dict:
    """重建 samples\\basic 并返回 {key: 绝对路径字符串}。"""
    paths: dict[str, str] = {}
    LAST_RUN["paths"] = paths
    LAST_RUN["notes"] = []
    LAST_RUN["skipped"] = []

    # 只允许重建项目根下的 samples\basic
    if BASIC.name != "basic" or BASIC.parent.resolve() != SAMPLES.resolve():
        raise RuntimeError(f"内部安全校验失败：样本目录异常 {BASIC}")
    if BASIC.exists():
        shutil.rmtree(BASIC)
    BASIC.mkdir(parents=True, exist_ok=True)

    def gen(key: str, filename: str, func, *args) -> None:
        target = BASIC / filename
        try:
            func(target, *args)
        except Exception as exc:  # 单个样本失败不拖垮其余样本
            _skip(f"{filename} 生成失败：{type(exc).__name__}: {exc}")
            return
        if not target.is_file():
            _skip(f"{filename} 生成后不存在")
            return
        if filename != "0字节.txt" and target.stat().st_size <= 0:
            _skip(f"{filename} 生成后为空文件")
            return
        paths[key] = str(target.resolve())

    # ---- 文档 ----
    gen("docx", "测试 文档.docx", _gen_docx)
    gen("xlsx", "表格.xlsx", _gen_xlsx)
    gen("pptx", "演示.pptx", _gen_pptx)
    gen("pdf", "报告.pdf", _gen_pdf)
    if "pdf" in paths:
        try:
            shutil.copyfile(paths["pdf"], BASIC / "报告2.pdf")
            paths["pdf2"] = str((BASIC / "报告2.pdf").resolve())
        except Exception as exc:
            _skip(f"报告2.pdf 复制失败：{exc}")
    gen("md", "说明.md", _write_text, MD_CONTENT)
    gen("html", "网页.html", _write_text, HTML_CONTENT)
    gen("csv", "数据.csv", _write_csv, CSV_ROWS)
    gen("json", "数据.json", _write_json)
    gen("xml", "数据.xml", _write_text, XML_CONTENT)
    gen("tsv", "数据.tsv", _write_csv, CSV_ROWS, "\t")
    gen("epub", "小册子.epub", _gen_epub)

    # ---- 图片 ----
    gen("png1", "图1.png", _gen_png1)
    gen("jpg2", "图2.jpg", _gen_jpg2)
    gen("webp3", "图3.webp", _gen_webp3)
    gen("bmp4", "图4.bmp", _gen_bmp4)
    gen("gif5", "图5.gif", _gen_gif5)
    gen("tif", "图集.tif", _gen_tif)
    gen("transparent_png", "透明.png", _gen_transparent_png)
    gen("photo_jpg", "照片.jpg", _gen_photo_jpg)

    # ---- 音视频 ----
    gen("wav", "声音.wav", _gen_wav)
    gen("mp4", "视频.mp4", _gen_mp4)
    gen("long_mp4", "长视频.mp4", _gen_long_mp4)

    # ---- 压缩包 ----
    gen("zip", "样本.zip", _gen_zip)
    gen("7z", "样本.7z", _gen_7z)
    gen("pack_src", "打包源.txt", _write_text, PACK_SRC_CONTENT)

    # ---- 边界样本 ----
    gen("cn_space_txt", "中文 空格 名称.txt", _write_text, CN_SPACE_TXT_CONTENT)
    gen("empty_txt", "0字节.txt", _gen_empty)
    gen("broken_docx", "损坏.docx", _gen_broken_docx)

    LAST_RUN["paths"] = paths
    print(f"[样本] 完成：共 {len(paths)} 个 → {BASIC}", flush=True)
    if LAST_RUN["skipped"]:
        print(f"[样本] 跳过 {len(LAST_RUN['skipped'])} 项：" + "；".join(LAST_RUN["skipped"]), flush=True)
    return paths


def main() -> int:
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    paths = build_all()
    print("样本路径字典：")
    for key, value in paths.items():
        print(f"  {key}: {value}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
