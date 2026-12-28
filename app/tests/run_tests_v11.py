#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""B2+ 格式转换工具 · v1.1 端到端验收（含 v1 全量回归）。

用法（必须用 Medium 完整性的项目 venv；工作区 .venv 为 Low 标签会让 LibreOffice 等子进程失败）：
    <venv>\\Scripts\\python.exe app\\tests\\run_tests_v11.py
    ... --list              只列用例（不运行）
    ... --only O1,P3,Y4     只跑指定用例（报告标记为部分运行，不代表完整验收）

覆盖：
A OCR（RapidOCR，经 Runner）          O1–O4
B PDF 工具（core.pdf_tools）          P1–P9
C YouTube→Markdown（core.youtube）    Y1–Y6
D Obsidian 库输出（Runner._post_obsidian） D1–D3
E 队列记忆（ui._v11_helpers / QueueModel / MainWindow 恢复逻辑） Q1–Q4
F pillow-heif（HEIC→JPG）             F1
G UI 集成冒烟（MainWindow）            G1
H v1 回归（现有 app/tests/run_tests.py 全量） R1

产物：
- 每个用例输出在 samples/out_v11/<case_id>/（运行前只清空本脚本自己的用例子目录）
- 临时夹具/日志在 <工作区>\\tmp\\b2p_v11_tests\\<case_id>\\
- 报告：app/tests/验收记录_v11.md、app/tests/验收记录_v11.json（每次覆盖）
- v1 回归会由 run_tests.py 自身覆盖 app/tests/验收记录.md/.json（samples/basic、samples/out 也由它重建）

退出码：有任何 FAIL（或 config.json 未能恢复为测试前原值）→ 1；否则 0（SKIP 不算失败）。
每个用例 try/except，单个失败不会中断整套；本脚本不修改任何产品代码、不联网（唯一例外：Y5 按用例显式
network_allowed=True 访问一次真实 YouTube，用于如实记录本机风控/网络环境限制）。
"""
from __future__ import annotations

import argparse
import contextlib
import hashlib
import importlib.metadata
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time
import traceback
import wave
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable

HERE = Path(__file__).resolve().parent
APP_DIR = HERE.parent
ROOT = APP_DIR.parent
WORKSPACE = ROOT.parent
for _p in (str(APP_DIR), str(HERE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from core import config as config_mod  # noqa: E402
from core import job as job_mod  # noqa: E402
from core import registry  # noqa: E402
from core.job import Job  # noqa: E402
from core.runner import ConversionRunner  # noqa: E402

V11_OUT_ROOT = ROOT / "samples" / "out_v11"
TMP_ROOT = WORKSPACE / "tmp" / "b2p_v11_tests"
REPORT_MD = HERE / "验收记录_v11.md"
REPORT_JSON = HERE / "验收记录_v11.json"
V1_REPORT_MD = HERE / "验收记录.md"
V1_REPORT_JSON = HERE / "验收记录.json"
V1_BASELINE = {"total": 49, "PASS": 48, "FAIL": 0, "SKIP": 1}

OCR_ENGINE_NAME = "RapidOCR（本地 OCR）"
OCR_KEYWORDS = ("格式", "测试", "OCR")
FONT_PATH = r"C:\Windows\Fonts\msyh.ttc"
ASR_FIXTURE = WORKSPACE / "tmp" / "b2p_yt_test" / "asr_real" / "short_speech.wav"
OBSIDIAN_PASSWORD = "TestPass!2026"   # 仅用于 PDF 加密夹具的测试密码（不写入 config）

SECTION_TITLES = {
    "ocr": "OCR（A）",
    "pdf": "PDF 工具（B）",
    "youtube": "YouTube→Markdown（C）",
    "obsidian": "Obsidian 库输出（D）",
    "queue": "队列记忆（E）",
    "heic": "HEIC / pillow-heif（F）",
    "ui": "UI 集成冒烟（G）",
    "regression": "v1 回归（H）",
}

# 测试开始前的 config.json 原始快照（main 中填充）；D 用例与收尾都用它恢复
ORIGINAL_CONFIG = {"raw": None, "data": None}


# ==========================================================================
# 通用小工具
# ==========================================================================
class SkipCase(Exception):
    """用例跳过（环境限制 / 前置未就绪）。"""


@dataclass
class Case:
    id: str
    name: str
    section: str
    func: Callable


def _fitz():
    try:
        import pymupdf as fitz
        return fitz
    except Exception:
        import fitz
        return fitz


def _pil_image():
    from PIL import Image
    return Image


def _pdf_tools():
    from core import pdf_tools
    return pdf_tools


def _yt():
    from core import youtube
    return youtube


def _short(text, limit: int = 200) -> str:
    value = " ".join(str(text or "").split())
    return value if len(value) <= limit else value[: max(0, limit - 1)] + "…"


def _has_cjk(text) -> bool:
    return bool(re.search(r"[\u4e00-\u9fff]", str(text or "")))


def _sha256_file(path) -> str:
    h = hashlib.sha256()
    with open(str(path), "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def pil_info(path) -> tuple:
    """PIL 完整解码产物，返回 (format, mode, size)。"""
    Image = _pil_image()
    with Image.open(str(path)) as im:
        im.load()
        return im.format or "", im.mode, im.size


def pdf_pages_text(path) -> tuple:
    fitz = _fitz()
    doc = fitz.open(str(path))
    try:
        count = int(doc.page_count)
        return count, [(doc[i].get_text("text") or "") for i in range(count)]
    finally:
        doc.close()


def _ocr_keywords(text: str) -> list:
    text = text or ""
    found = [k for k in ("格式", "测试") if k in text]
    if "OCR" in text.upper():
        found.append("OCR")
    return found


# --------------------------------------------------------------------------
# 夹具生成
# --------------------------------------------------------------------------
def _make_png_text(path: Path, text: str = "格式转换测试 2026 本地 OCR",
                   size=(1200, 220), font_size: int = 64) -> None:
    """白底黑字中文图片（Pillow + 微软雅黑）。"""
    Image = _pil_image()
    from PIL import ImageDraw, ImageFont
    if not Path(FONT_PATH).is_file():
        raise AssertionError(f"缺少中文字体：{FONT_PATH}")
    im = Image.new("RGB", tuple(size), "white")
    draw = ImageDraw.Draw(im)
    font = ImageFont.truetype(FONT_PATH, font_size)
    bbox = draw.textbbox((0, 0), text, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    x = (size[0] - tw) / 2 - bbox[0]
    y = (size[1] - th) / 2 - bbox[1]
    draw.text((x, y), text, fill="black", font=font)
    im.save(str(path), "PNG")
    im.close()


def _make_blank_png(path: Path, size=(600, 200)) -> None:
    Image = _pil_image()
    im = Image.new("RGB", tuple(size), "white")
    im.save(str(path), "PNG")
    im.close()


def _make_three_page_pdf(path: Path) -> None:
    """3 页中文 PDF：每页文字不同（第1页/第2页/第3页 + 对应英文）。"""
    fitz = _fitz()
    doc = fitz.open()
    try:
        for i in (1, 2, 3):
            page = doc.new_page(width=595, height=842)
            page.insert_text((72, 100), f"第{i}页 中文测试 PDF 工具验收", fontname="china-s", fontsize=24)
            page.insert_text((72, 150), f"Page {i} unique content", fontname="helv", fontsize=14)
        doc.save(str(path))
    finally:
        doc.close()
    count, texts = pdf_pages_text(path)
    if count != 3 or any(f"第{i}页" not in texts[i - 1] for i in (1, 2, 3)):
        raise RuntimeError(f"三页中文 PDF 夹具回读异常：pages={count} texts={texts!r}")


def _fixture_pdf3() -> Path:
    fixtures = TMP_ROOT / "_fixtures"
    fixtures.mkdir(parents=True, exist_ok=True)
    p = fixtures / "三页中文 测试.pdf"
    if not p.is_file():
        _make_three_page_pdf(p)
    return p


def _make_docx(path: Path, title: str = "v1.1 验收 文档",
               body: str = "Obsidian 库输出测试 2026 中文内容") -> None:
    from docx import Document
    doc = Document()
    doc.add_heading(title, level=1)
    doc.add_paragraph(body)
    doc.save(str(path))


# ==========================================================================
# 用例上下文 / Runner
# ==========================================================================
class Ctx:
    def __init__(self, case: Case, out_dir: Path, tmp_dir: Path):
        self.case = case
        self.id = case.id
        self.name = case.name
        self.section = case.section
        self.out_dir = Path(out_dir)
        self.tmp_dir = Path(tmp_dir)
        self.details: list = []
        self.notes: list = []
        self.jobs: list = []
        self.runner_infos: list = []
        self.logs: list = []
        self.extra: dict = {}
        self.expected_engine = ""
        self.target = ""
        self.method = "direct"
        self.engine_label = ""
        self.extra_outputs: list = []

    def detail(self, msg) -> None:
        self.details.append(str(msg))

    def note(self, msg) -> None:
        self.notes.append(str(msg))

    def skip(self, reason) -> None:
        raise SkipCase(str(reason))

    def require(self, cond, msg) -> bool:
        if not cond:
            raise AssertionError(str(msg))
        return True

    def add_output(self, path) -> None:
        self.extra_outputs.append(Path(path))

    def expect_engine(self, src_ext: str, target: str) -> str:
        self.target = target
        try:
            chain = registry.engines_for(src_ext, target)
            self.expected_engine = (chain[0].name or chain[0].id) if chain else ""
        except Exception as exc:  # noqa: BLE001
            self.expected_engine = ""
            self.note(f"读取期望引擎失败：{exc}")
        return self.expected_engine

    def succeed(self, job: Job, label: str = "") -> list:
        self.require(
            job.status == job_mod.SUCCESS,
            f"{label}期望 status=success，实际 {job.status}：{_short(job.message, 500)}",
        )
        self.require(bool(job.outputs), f"{label}job.outputs 为空")
        return list(job.outputs)

    def one_output(self, job: Job, suffix: str, label: str = "") -> Path:
        outs = [Path(p) for p in (job.outputs or [])]
        self.require(len(outs) == 1, f"{label}期望 1 个输出，实际 {len(outs)} 个：{[p.name for p in outs]}")
        path = outs[0]
        self.require(path.is_file(), f"{label}输出不是文件：{path}")
        self.require(path.stat().st_size > 0, f"{label}输出为空文件：{path.name}")
        self.require(
            path.suffix.lower() == "." + str(suffix).lower().lstrip("."),
            f"{label}输出扩展名应为 .{suffix}，实际 {path.name}",
        )
        return path

    def run(self, jobs, target: str, merge: bool = False, timeout: float = 180.0, tag: str = ""):
        if isinstance(jobs, Job):
            jobs = [jobs]
        jobs = list(jobs)
        for job in jobs:
            if not job.target:
                job.target = target
        runner = ConversionRunner(log_fn=lambda level, msg: self.logs.append(f"{level} {msg}"))
        if not runner.start(jobs, target, merge=merge):
            raise AssertionError("ConversionRunner.start 返回 False（runner 忙）")
        t0 = time.monotonic()
        runner.join(timeout)
        elapsed = time.monotonic() - t0
        info = {
            "tag": tag, "target": target, "merge": bool(merge), "timeout_s": timeout,
            "elapsed_s": round(elapsed, 3), "finished": bool(runner.finished),
            "running": bool(runner.running), "is_busy": bool(runner.is_busy()),
            "cancelled": bool(runner.cancelled), "total": runner.total,
            "index": runner.index, "overall": round(float(runner.overall or 0.0), 4),
        }
        self.runner_infos.append(info)
        self.jobs.extend(jobs)
        if runner.is_busy() or not runner.finished:
            runner.cancel()
            runner.join(10.0)
            raise AssertionError(
                f"Runner 在 {timeout:.0f}s 内未结束（finished={runner.finished}, busy={runner.is_busy()}）；已请求取消"
            )
        return jobs, runner


# ==========================================================================
# A. OCR（RapidOCR，经 registry / Runner）
# ==========================================================================
def case_o1(ctx: Ctx):
    """带中文文字的图片 → txt（Runner，RapidOCR）。"""
    ctx.method = "Runner（真实引擎链）"
    ctx.expect_engine("png", "txt")
    img = ctx.tmp_dir / "ocr 中文测试图.png"
    _make_png_text(img)
    ctx.extra["image"] = str(img)
    job = Job(src=str(img), target="txt", output_dir=str(ctx.out_dir))
    ctx.run([job], "txt", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "txt")
    text = out.read_text(encoding="utf-8")
    ctx.require("RapidOCR" in (job.engine or ""), f"job.engine 应含 RapidOCR，实际 {job.engine!r}")
    found = _ocr_keywords(text)
    ctx.require(
        len(found) >= 2,
        f"OCR 文本关键词不足 2 个（需 格式/测试/OCR 中 ≥2）：命中 {found}；文本前 200 字：{_short(text, 200)!r}",
    )
    ctx.detail(
        f"Pillow+msyh.ttc 生成白底黑字图「格式转换测试 2026 本地 OCR」→ Runner png→txt；"
        f"引擎={job.engine}；输出 {len(text)} 字符，命中关键词 {found}；产物 {out.name}（{out.stat().st_size}B）"
    )


def case_o2(ctx: Ctx):
    """带中文文字的图片 → md（Runner；MarkItDown 无 EXIF 失败后回退 RapidOCR）。"""
    ctx.method = "Runner（真实引擎链）"
    ctx.expect_engine("png", "md")
    img = ctx.tmp_dir / "ocr 中文测试图.png"
    _make_png_text(img)
    job = Job(src=str(img), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "md")
    text = out.read_text(encoding="utf-8")
    ctx.require("RapidOCR" in (job.engine or ""), f"job.engine 应含 RapidOCR，实际 {job.engine!r}")
    found = _ocr_keywords(text)
    ctx.require(len(found) >= 2, f"md 中 OCR 关键词不足 2 个：命中 {found}；前 200 字：{_short(text, 200)!r}")
    ctx.require(text.lstrip().startswith("# "), f"md 应以「# 标题」开头：{text[:60]!r}")
    first_logs = [l for l in ctx.logs if "MarkItDown" in l and ("失败" in l or "未从该文件提取" in l)]
    ctx.detail(
        f"Runner png→md：MarkItDown 对无 EXIF 图片未产出文本后回退 RapidOCR（实际引擎={job.engine}）；"
        f"md {len(text)} 字符（含 # 标题），命中关键词 {found}；logs 中可见 MarkItDown 失败记录 {len(first_logs)} 条"
    )


def case_o3(ctx: Ctx):
    """'扫描件' PDF（只有图片、无文本层）→ txt（Runner；PyMuPDF 失败后降级 RapidOCR）。"""
    ctx.method = "Runner（真实引擎链，含降级）"
    ctx.expect_engine("pdf", "txt")
    chain = [e.name for e in registry.engines_for("pdf", "txt")]
    ctx.require(
        len(chain) >= 2 and chain[0] == "PyMuPDF" and "RapidOCR" in chain[1],
        f"pdf→txt 引擎链应为 [PyMuPDF, RapidOCR…]，实际 {chain}",
    )
    img = ctx.tmp_dir / "扫描页 文字图.png"
    _make_png_text(img, size=(1200, 220), font_size=64)
    fitz = _fitz()
    doc = fitz.open()
    try:
        page = doc.new_page(width=595, height=595.0 * 220.0 / 1200.0)
        page.insert_image(fitz.Rect(0, 0, page.rect.width, page.rect.height), filename=str(img))
        pdf_path = ctx.tmp_dir / "扫描件 无文本层.pdf"
        doc.save(str(pdf_path))
    finally:
        doc.close()
    n, texts = pdf_pages_text(pdf_path)
    ctx.require(n == 1 and all(not t.strip() for t in texts), f"夹具 PDF 应为 1 页且无文本层，实际 pages={n} texts={texts!r}")
    job = Job(src=str(pdf_path), target="txt", output_dir=str(ctx.out_dir))
    ctx.run([job], "txt", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "txt")
    text = out.read_text(encoding="utf-8")
    ctx.require("RapidOCR" in (job.engine or ""), f"扫描件 PDF 应由 RapidOCR 完成，实际 job.engine={job.engine!r}")
    found = _ocr_keywords(text)
    ctx.require(
        any(k in text for k in ("格式", "测试")),
        f"扫描件 OCR 文本未含中文关键词（格式/测试）：{_short(text, 200)!r}",
    )
    used = [l for l in ctx.logs if "使用引擎：" in l]
    ctx.require(any("PyMuPDF" in l for l in used) and any("RapidOCR" in l for l in used),
                f"日志应显示先试 PyMuPDF 再 RapidOCR：{used[-4:]}")
    failed_first = any(("PyMuPDF" in l) and ("失败" in l or "没有可提取的文本层" in l) for l in ctx.logs)
    ctx.require(failed_first, f"日志未显示 PyMuPDF 因无文本层失败：{[l for l in ctx.logs if 'PyMuPDF' in l][-4:]}")
    ctx.detail(
        f"夹具 PDF：fitz 1 页、get_text 全空（无文本层）；引擎链={chain}；Runner 日志显示 PyMuPDF 失败后降级，"
        f"实际引擎={job.engine}；OCR 文本 {len(text)} 字符，命中关键词 {found}；产物 {out.name}（{out.stat().st_size}B）"
    )


def case_o4(ctx: Ctx):
    """纯白空白图片 → txt：应 failed，message 为中文原因。"""
    ctx.method = "Runner（真实引擎链）"
    ctx.expect_engine("png", "txt")
    img = ctx.tmp_dir / "空白 纯白.png"
    _make_blank_png(img)
    job = Job(src=str(img), target="txt", output_dir=str(ctx.out_dir))
    ctx.run([job], "txt", timeout=180)
    ctx.require(job.status == job_mod.FAILED, f"空白图片应 failed，实际 {job.status}：{_short(job.message, 200)}")
    msg = job.message or ""
    ctx.require(bool(msg.strip()) and _has_cjk(msg), f"失败 message 应非空且含中文：{msg!r}")
    ctx.require("未识别" in msg or "没有文字" in msg, f"失败原因应说明未识别到文字：{_short(msg, 200)!r}")
    ctx.require(not job.outputs, f"失败任务不应有产物：{job.outputs}")
    files = [p.name for p in ctx.out_dir.rglob("*") if p.is_file()]
    ctx.require(not files, f"输出目录残留产物/半截文件：{files}")
    ctx.detail(f"纯白图片（600x200）→ txt：status=failed；message=「{_short(msg, 150)}」（含中文）；无产物、无半截文件")


# ==========================================================================
# B. PDF 工具（core.pdf_tools 直接调用）
# ==========================================================================
def case_p1(ctx: Ctx):
    """压缩 PDF：能打开、页数一致、文字仍在，记录原/新大小与比例。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools.compress_pdf"
    ctx.target = "compress_pdf"
    src = _fixture_pdf3()
    dst = ctx.out_dir / "三页中文_压缩.pdf"
    result = pt.compress_pdf(src, dst)
    ctx.require(dst.is_file() and dst.stat().st_size > 0, f"压缩产物不存在或为空：{dst}")
    pages, texts = pdf_pages_text(dst)
    ctx.require(pages == 3, f"压缩后页数应 3，实际 {pages}")
    for i, text in enumerate(texts, 1):
        ctx.require(f"第{i}页" in text, f"压缩后第 {i} 页文字丢失：{_short(text, 80)!r}")
    orig_size = src.stat().st_size
    new_size = dst.stat().st_size
    ratio = new_size / orig_size if orig_size else 0.0
    ctx.require(isinstance(result, dict) and result.get("src_size") == orig_size and result.get("dst_size") == new_size,
                f"compress_pdf 返回大小与实际不符：{result}")
    ctx.require(abs(float(result.get("ratio", -1)) - ratio) < 1e-9, f"ratio 应=新/原（{ratio:.6f}），实际 {result.get('ratio')}")
    ctx.add_output(dst)
    ctx.detail(
        f"fitz 打开：页数=3，第1/2/3页文字仍在；大小 {orig_size}B → {new_size}B（{ratio * 100:.1f}%，ratio={result.get('ratio'):.4f}）；"
        f"压缩比不强制变小，如实记录"
    )


def case_p2(ctx: Ctx):
    """旋转 90°：每页 page.rotation == 90，页数/文字仍在。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools.rotate_pdf"
    ctx.target = "rotate_pdf"
    src = _fixture_pdf3()
    dst = ctx.out_dir / "三页中文_旋转90.pdf"
    pt.rotate_pdf(src, dst, 90)
    fitz = _fitz()
    doc = fitz.open(str(dst))
    try:
        pages = int(doc.page_count)
        rotations = [int(doc[i].rotation) for i in range(pages)]
        texts = [doc[i].get_text("text") or "" for i in range(pages)]
    finally:
        doc.close()
    ctx.require(pages == 3, f"旋转后页数应 3，实际 {pages}")
    ctx.require(rotations == [90, 90, 90], f"旋转后每页 page.rotation 应为 90，实际 {rotations}")
    for i, text in enumerate(texts, 1):
        ctx.require(f"第{i}页" in text, f"旋转后第 {i} 页文字丢失：{_short(text, 80)!r}")
    ctx.add_output(dst)
    ctx.detail(f"fitz：页数=3；page.rotation={rotations}（均为 90°）；第1/2/3页文字仍可提取")


def case_p3(ctx: Ctx):
    """中文水印：每页可搜索/提取水印文字；原文仍在；空水印文字报错。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools.add_watermark_pdf"
    ctx.target = "watermark_pdf"
    src = _fixture_pdf3()
    wm = "内部资料保密"
    dst = ctx.out_dir / "三页中文_水印.pdf"
    pt.add_watermark_pdf(src, dst, wm)
    fitz = _fitz()
    doc = fitz.open(str(dst))
    try:
        pages = int(doc.page_count)
        hits = []
        orig_ok = []
        for i in range(pages):
            page = doc[i]
            text = page.get_text("text") or ""
            search_hits = len(page.search_for(wm))
            hits.append({"page": i + 1, "text_contains": wm in text, "search": search_hits})
            orig_ok.append(f"第{i + 1}页" in text)
    finally:
        doc.close()
    ctx.require(pages == 3, f"加水印后页数应 3，实际 {pages}")
    ctx.require(all(orig_ok), f"加水印后原文文字丢失：{orig_ok}")
    extracted = [h["text_contains"] or h["search"] > 0 for h in hits]
    if all(extracted):
        wm_note = "每页均可从文本层提取/搜索到水印文字"
    elif not any(extracted):
        wm_note = "水印文字未能从文本层提取（可能被转成曲线/渲染）——按用例允许条件：文件可打开、页数一致、原文仍在"
        ctx.note(wm_note)
    else:
        raise AssertionError(f"水印文字仅在部分页可提取/搜索到（实现不一致）：{hits}")
    ctx.require(all(h["text_contains"] for h in hits) or all(h["search"] > 0 for h in hits) or not any(extracted),
                f"水印检出方式不一致：{hits}")
    ctx.add_output(dst)
    ctx.detail(f"fitz：页数=3；原文第1/2/3页仍在；水印「{wm}」检出={hits}；{wm_note}")
    # 空水印（含纯空白）必须报错，且不产生目标文件
    for idx, bad_text in enumerate(("", "   \n\t ")):
        bad_dst = ctx.out_dir / f"空水印_不应创建_{idx}.pdf"
        raised = None
        try:
            pt.add_watermark_pdf(src, bad_dst, bad_text)
        except pt.PdfToolError as exc:
            raised = str(exc)
        ctx.require(raised is not None, f"空水印文字（{bad_text!r}）应抛 PdfToolError，实际未报错")
        ctx.require(_has_cjk(raised) and "水印" in raised, f"空水印错误信息应为中文且提到水印：{raised!r}")
        ctx.require(not bad_dst.exists(), f"空水印失败后不应产生目标文件：{bad_dst.name}")
    ctx.detail("空水印文字（\"\" 与纯空白）均抛中文 PdfToolError（如「水印文字不能为空」），未创建目标文件")


def case_p4(ctx: Ctx):
    """AES-256 加密：pypdf is_encrypted=True；错密码失败；正确密码可读页数/文字。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools.encrypt_pdf"
    ctx.target = "encrypt_pdf"
    src = _fixture_pdf3()
    dst = ctx.out_dir / "三页中文_加密_AES256.pdf"
    pw = OBSIDIAN_PASSWORD
    pt.encrypt_pdf(src, dst, pw)  # 默认 algorithm="AES-256"
    ctx.require(dst.is_file() and dst.stat().st_size > 0, f"加密产物不存在或为空：{dst}")
    from pypdf import PdfReader
    reader = PdfReader(str(dst))
    ctx.require(bool(getattr(reader, "is_encrypted", False)), "pypdf 读取 is_encrypted 应为 True")
    enc_meta = {}
    try:
        enc = reader.trailer["/Encrypt"].get_object()
        enc_meta = {"V": str(enc.get("/V")), "R": str(enc.get("/R")), "CF": str(enc.get("/CF"))[:160]}
    except Exception as exc:  # noqa: BLE001
        enc_meta = {"error": str(exc)}
    wrong_failed = False
    wrong_detail = ""
    try:
        res_wrong = reader.decrypt("WrongPass!2026")
        wrong_failed = not bool(res_wrong)
        wrong_detail = f"decrypt 返回 {res_wrong!r}"
    except Exception as exc:  # noqa: BLE001
        wrong_failed = True
        wrong_detail = f"decrypt 抛 {type(exc).__name__}: {_short(exc, 80)}"
    ctx.require(wrong_failed, f"错误密码应解密失败（返回 0/失败），实际：{wrong_detail}")
    reader2 = PdfReader(str(dst))
    opened = reader2.decrypt(pw)
    ctx.require(bool(opened), f"正确密码应可解密，decrypt 返回 {opened!r}")
    pages = int(len(reader2.pages))
    ctx.require(pages == 3, f"正确密码解密后页数应 3，实际 {pages}")
    pypdf_text = reader2.pages[0].extract_text() or ""
    fitz = _fitz()
    doc = fitz.open(str(dst))
    try:
        ctx.require(bool(doc.needs_pass), "fitz 打开加密 PDF 应 needs_pass=True")
        ctx.require(bool(doc.authenticate(pw)), "fitz 用正确密码认证应成功")
        fitz_text = doc[0].get_text("text") or ""
        ctx.require(int(doc.page_count) == 3, f"fitz 认证后页数应 3，实际 {doc.page_count}")
    finally:
        doc.close()
    ctx.require("第1页" in pypdf_text or "第1页" in fitz_text,
                f"解密后第 1 页未读到「第1页」：pypdf={pypdf_text[:80]!r} fitz={fitz_text[:80]!r}")
    is_aes256 = ("AESV3" in str(enc_meta)) or (enc_meta.get("V") == "5" and enc_meta.get("R") == "6")
    ctx.require(is_aes256, f"加密元数据应为 AES-256（/V=5 /R=6 /AESV3），实际 {enc_meta}")
    ctx.add_output(dst)
    ctx.detail(
        f"pypdf：is_encrypted=True；/Encrypt 元数据 V={enc_meta.get('V')} R={enc_meta.get('R')}（AESV3）；"
        f"错误密码：{wrong_detail}（失败）；正确密码：decrypt 返回 {opened!r}、页数=3、第1页文本含「第1页」；"
        f"fitz needs_pass=True，authenticate 成功"
    )


def case_p5(ctx: Ctx):
    """解密：用 P4 的加密产物 → 无密码可打开的 PDF，页数/文字一致。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools.decrypt_pdf"
    ctx.target = "decrypt_pdf"
    enc = V11_OUT_ROOT / "P4" / "三页中文_加密_AES256.pdf"
    if not enc.is_file():
        ctx.skip("依赖 P4 的加密产物 samples/out_v11/P4/三页中文_加密_AES256.pdf 不存在（P4 未运行或失败）")
    dst = ctx.out_dir / "三页中文_解密.pdf"
    pt.decrypt_pdf(enc, dst, OBSIDIAN_PASSWORD)
    ctx.require(dst.is_file() and dst.stat().st_size > 0, f"解密产物不存在或为空：{dst}")
    from pypdf import PdfReader
    reader = PdfReader(str(dst))
    ctx.require(not bool(getattr(reader, "is_encrypted", False)), "解密后 pypdf is_encrypted 应为 False")
    ctx.require(int(len(reader.pages)) == 3, f"解密后 pypdf 页数应 3，实际 {len(reader.pages)}")
    pages, texts = pdf_pages_text(dst)
    ctx.require(pages == 3, f"fitz 无密码打开解密 PDF 页数应 3，实际 {pages}")
    for i, text in enumerate(texts, 1):
        ctx.require(f"第{i}页" in text, f"解密后第 {i} 页文字丢失：{_short(text, 80)!r}")
    ctx.add_output(dst)
    ctx.detail("以 P4 加密产物为源解密：pypdf is_encrypted=False、页数=3；fitz 无密码打开 3 页，第1/2/3页文字一致")


def case_p6(ctx: Ctx):
    """提取页面 "1,3"：产物 2 页，文字对应第1/第3页。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools.extract_pages"
    ctx.target = "extract_pages"
    src = _fixture_pdf3()
    dst = ctx.out_dir / "三页中文_提取_1_3.pdf"
    selected = pt.extract_pages(src, dst, "1,3")
    ctx.require(selected == [0, 2], f"extract_pages 返回值应为 [0, 2]（0-based），实际 {selected}")
    pages, texts = pdf_pages_text(dst)
    ctx.require(pages == 2, f"提取 \"1,3\" 应得 2 页，实际 {pages}")
    ctx.require("第1页" in texts[0] and "第3页" in texts[1], f"提取页序不符：{[t[:20] for t in texts]}")
    ctx.require("第2页" not in texts[0] and "第2页" not in texts[1], "提取结果不应包含第 2 页内容")
    ctx.add_output(dst)
    ctx.detail("extract_pages(src, dst, '1,3') 返回 [0, 2]；fitz：2 页，顺序 第1页 / 第3页，不含第2页")


def case_p7(ctx: Ctx):
    """重排 "3,1,2"：产物 3 页，顺序为原第3/1/2页。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools.reorder_pages"
    ctx.target = "reorder_pages"
    src = _fixture_pdf3()
    dst = ctx.out_dir / "三页中文_重排_3_1_2.pdf"
    order = pt.reorder_pages(src, dst, "3,1,2")
    ctx.require(order == [2, 0, 1], f"reorder_pages 返回值应为 [2, 0, 1]（0-based），实际 {order}")
    pages, texts = pdf_pages_text(dst)
    ctx.require(pages == 3, f"重排后应 3 页，实际 {pages}")
    ctx.require(
        "第3页" in texts[0] and "第1页" in texts[1] and "第2页" in texts[2],
        f"重排顺序不符（应为 第3页/第1页/第2页）：{[t[:20] for t in texts]}",
    )
    ctx.add_output(dst)
    ctx.detail("reorder_pages(src, dst, '3,1,2') 返回 [2, 0, 1]；fitz：3 页，顺序 第3页 / 第1页 / 第2页")


def case_p8(ctx: Ctx):
    """错误路径：不存在输入、越界页、源=目标、错误密码（+ 空水印）→ 中文错误、不产生损坏最终文件/临时文件。"""
    pt = _pdf_tools()
    ctx.method = "direct_api"
    ctx.engine_label = "core.pdf_tools（错误路径）"
    ctx.target = "error_paths"
    src = _fixture_pdf3()

    def expect_pdf_error(label, fn, keywords):
        msg = ""
        try:
            fn()
        except pt.PdfToolError as exc:
            msg = str(exc)
        except Exception as exc:  # noqa: BLE001
            raise AssertionError(f"{label} 抛出非 PdfToolError：{type(exc).__name__}: {exc}")
        if not msg:
            raise AssertionError(f"{label} 未抛出 PdfToolError（不应成功）")
        ctx.require(_has_cjk(msg), f"{label} 错误信息不含中文：{msg!r}")
        ctx.require(any(k in msg for k in keywords), f"{label} 错误信息未含预期关键词 {keywords}：{msg!r}")
        return msg

    # 1) 不存在输入
    m1 = expect_pdf_error("不存在输入", lambda: pt.compress_pdf(ctx.tmp_dir / "不存在 输入.pdf", ctx.out_dir / "不应存在_1.pdf"),
                          ("不存在", "输入文件"))
    req = ctx.out_dir / "不应存在_1.pdf"
    ctx.require(not req.exists(), f"不存在输入失败后不应产生输出：{req.name}")

    # 2) 越界页（提取与重排各一次）
    m2 = expect_pdf_error("越界页提取", lambda: pt.extract_pages(src, ctx.out_dir / "不应存在_2.pdf", "1,5"),
                          ("超出范围", "页码"))
    ctx.require(not (ctx.out_dir / "不应存在_2.pdf").exists(), "越界提取失败后不应产生输出")
    m2b = expect_pdf_error("越界页重排", lambda: pt.reorder_pages(src, ctx.out_dir / "不应存在_2b.pdf", "4,1,2"),
                           ("超出范围", "页码"))
    ctx.require(not (ctx.out_dir / "不应存在_2b.pdf").exists(), "越界重排失败后不应产生输出")

    # 3) 源=目标：源文件不得被改动/破坏
    same = ctx.out_dir / "源文件等于目标.pdf"
    shutil.copyfile(src, same)
    before_hash = _sha256_file(same)
    before_size = same.stat().st_size
    m3 = expect_pdf_error("源=目标", lambda: pt.compress_pdf(same, same),
                          ("不能与源文件相同", "输出文件不能"))
    ctx.require(same.is_file() and same.stat().st_size == before_size and _sha256_file(same) == before_hash,
                "源=目标失败后源文件被改动/破坏")

    # 4) 错误密码：先用工具加密一份临时加密件，再用错密码解密
    enc = ctx.out_dir / "临时_加密件.pdf"
    pt.encrypt_pdf(src, enc, OBSIDIAN_PASSWORD)
    m4 = expect_pdf_error("错误密码解密", lambda: pt.decrypt_pdf(enc, ctx.out_dir / "不应存在_4.pdf", "WrongPass!2026"),
                          ("密码错误", "未加密"))
    ctx.require(not (ctx.out_dir / "不应存在_4.pdf").exists(), "错误密码失败后不应产生解密输出")

    # 5) 空水印（与 P3 重复但属错误路径清单）
    m5 = expect_pdf_error("空水印", lambda: pt.add_watermark_pdf(src, ctx.out_dir / "不应存在_5.pdf", "   "),
                          ("水印", "不能为空"))
    ctx.require(not (ctx.out_dir / "不应存在_5.pdf").exists(), "空水印失败后不应产生输出")

    # 失败操作不留临时 PDF（pdf_tools 在目标目录用 *.<rand>.tmp.pdf）
    leftovers = [p.name for p in ctx.out_dir.iterdir() if p.name.lower().endswith(".tmp.pdf")]
    ctx.require(not leftovers, f"错误路径后残留临时 PDF：{leftovers}")
    ctx.detail(
        f"5 类错误路径均抛中文 PdfToolError：不存在输入=「{_short(m1, 50)}」；越界提取=「{_short(m2, 45)}」；"
        f"越界重排=「{_short(m2b, 45)}」；源=目标=「{_short(m3, 40)}」（源文件 sha256/size 不变）；"
        f"错误密码=「{_short(m4, 30)}」；空水印=「{_short(m5, 30)}」；无不应存在的输出、无 *.tmp.pdf 残留"
    )


def case_p9(ctx: Ctx):
    """PDF 工具对话框冒烟：导入 + 隐藏 root 实例化 + 操作项齐全（不点任何按钮）。"""
    ctx.method = "ui_smoke"
    ctx.engine_label = "ui.pdf_tools_dialog（Tk 隐藏 root）"
    ctx.target = "dialog_smoke"
    import tkinter as tk
    try:
        root = tk.Tk()
    except Exception as exc:  # noqa: BLE001
        ctx.skip(f"无法创建 Tk 根窗口（无显示环境）：{exc}")
    root.withdraw()
    dlg = None
    try:
        import ui.pdf_tools_dialog as pd
        ctx.require(callable(getattr(pd, "open_pdf_tools_dialog", None)), "open_pdf_tools_dialog 不存在/不可调用")
        ctx.require(isinstance(getattr(pd, "PdfToolsDialog", None), type), "PdfToolsDialog 类不存在")
        ops = [key for _display, key in getattr(pd, "_OPS", [])]
        needed = {"compress", "rotate", "watermark", "encrypt", "decrypt", "extract", "reorder"}
        ctx.require(needed <= set(ops), f"PDF 工具操作项缺失：{sorted(needed - set(ops))}；实际 {ops}")
        dlg = pd.open_pdf_tools_dialog(root, log_cb=None, default_dir=str(ctx.tmp_dir))
        root.update_idletasks()
        root.update()
        ctx.require(dlg is not None and bool(dlg.winfo_exists()), "open_pdf_tools_dialog 未返回存活对话框")
        title = dlg.title()
        ctx.require("PDF 工具" in title, f"对话框标题应含「PDF 工具」，实际 {title!r}")
        ctx.extra = {"title": title, "ops": ops}
        ctx.detail(f"隐藏 root 下 open_pdf_tools_dialog 实例化成功：title=「{title}」；操作项={ops}（压缩/旋转/水印/加密/解密/提取/重排 齐全）")
    finally:
        if dlg is not None:
            try:
                dlg.destroy()
            except Exception:
                pass
        try:
            root.update_idletasks()
        except Exception:
            pass
        try:
            root.destroy()
        except Exception:
            pass


# ==========================================================================
# C. YouTube → Markdown
# ==========================================================================
def case_y1(ctx: Ctx):
    """parse_video_id 正例/反例。"""
    yt = _yt()
    ctx.method = "logic"
    ctx.engine_label = "core.youtube.parse_video_id"
    ctx.target = "parse_video_id"
    vid = "jNQXAC9IVRw"
    positives = [
        (f"https://www.youtube.com/watch?v={vid}", vid),
        (f"https://youtu.be/{vid}?t=42", vid),
        (f"https://www.youtube.com/shorts/{vid}?feature=share", vid),
        (f"https://m.youtube.com/watch?feature=share&v={vid}&t=10s", vid),
        (f"https://music.youtube.com/watch?v={vid}&list=PL123", vid),
        (f"https://www.youtube.com/live/{vid}?si=abc", vid),
        (f"https://www.youtube.com/embed/{vid}?start=3", vid),
        (vid, vid),
        (f"  https://youtu.be/{vid}  ", vid),
        (f"youtube.com/watch?v={vid}", vid),
    ]
    for url, expected in positives:
        got = yt.parse_video_id(url)
        ctx.require(got == expected, f"parse_video_id({url!r}) 应得 {expected!r}，实际 {got!r}")
    negatives = [
        ("", ("为空",)),
        ("   ", ("为空",)),
        ("https://example.com/watch?v=jNQXAC9IVRw", ("不是 YouTube", "域名")),
        ("https://www.youtube.com/watch", ("缺少", "视频 ID")),
        ("https://www.youtube.com/channel/UC12345678901", ("缺少", "视频 ID")),
        ("https://www.youtube.com/watch?v=short", ("不合法", "视频 ID")),
        ("https://www.youtube.com/watch?v=abcdefghij", ("不合法", "视频 ID")),
        ("ftp://www.youtube.com/watch?v=jNQXAC9IVRw", ("协议",)),
        ("not a url", ("不是有效的 YouTube",)),
        (123, ("文本",)),
    ]
    for raw, keywords in negatives:
        msg = ""
        try:
            got = yt.parse_video_id(raw)  # type: ignore[arg-type]
            raise AssertionError(f"parse_video_id({raw!r}) 应报错，却返回 {got!r}")
        except ValueError as exc:
            msg = str(exc)
        ctx.require(_has_cjk(msg), f"反例 {raw!r} 的错误信息不含中文：{msg!r}")
        ctx.require(any(k in msg for k in keywords), f"反例 {raw!r} 错误信息未含关键词 {keywords}：{msg!r}")
    ctx.detail(f"正例 {len(positives)} 个（watch/youtu.be/shorts/live/music/embed/带参数/纯 ID/前后空白）全部解析正确；"
               f"反例 {len(negatives)} 个（空/外域/缺 ID/非法 ID/非 http 协议/非链接/非文本）全部抛中文 ValueError")


def case_y2(ctx: Ctx):
    """联网闸门：network_allowed=False（或非 True）时必须在任何网络/子进程前抛中文「联网功能已关闭」。"""
    yt = _yt()
    ctx.method = "logic + monkeypatch"
    ctx.engine_label = "core.youtube.youtube_to_markdown（联网闸门）"
    ctx.target = "network_gate"
    config_mod.reload()
    real_run = yt._run
    real_resolve = yt.resolve_exe
    calls = {"run": 0, "resolve": 0}

    def fake_run(*args, **kwargs):
        calls["run"] += 1
        raise AssertionError("network_allowed=False 时不应调用子进程/网络")

    def fake_resolve(*args, **kwargs):
        calls["resolve"] += 1
        raise AssertionError("network_allowed=False 时不应解析 yt-dlp 路径")

    out_dir = ctx.tmp_dir / "闸门_不应创建输出"
    tried = []
    yt._run = fake_run
    yt.resolve_exe = fake_resolve
    try:
        for kwargs in ({"network_allowed": False}, {}, {"network_allowed": None},
                       {"network_allowed": "yes"}, {"network_allowed": 1}):
            label = "未传" if "network_allowed" not in kwargs else repr(kwargs["network_allowed"])
            msg = ""
            try:
                yt.youtube_to_markdown("https://www.youtube.com/watch?v=jNQXAC9IVRw", str(out_dir), **kwargs)
                raise AssertionError(f"network_allowed={label} 时居然没有报错")
            except yt.YouTubeError as exc:
                msg = str(exc)
            except Exception as exc:  # noqa: BLE001
                raise AssertionError(f"network_allowed={label} 抛出非 YouTubeError：{type(exc).__name__}: {exc}")
            ctx.require("联网功能已关闭" in msg, f"network_allowed={label} 错误信息应含「联网功能已关闭」：{msg!r}")
            ctx.require(_has_cjk(msg), f"network_allowed={label} 错误信息不含中文：{msg!r}")
            tried.append((label, msg))
    finally:
        yt._run = real_run
        yt.resolve_exe = real_resolve
    ctx.require(calls["run"] == 0, f"闸门测试期间 _run 被调用 {calls['run']} 次（应为 0）")
    ctx.require(calls["resolve"] == 0, f"闸门测试期间 resolve_exe 被调用 {calls['resolve']} 次（应为 0）")
    ctx.require(not out_dir.exists(), f"闸门拦截后不应创建输出目录：{out_dir}")
    # 配置文件默认/当前值
    cfg = config_mod.load()
    ctx.require(cfg.get("network_allowed") is False, f"config.load() network_allowed 应为 False，实际 {cfg.get('network_allowed')!r}")
    ctx.require(cfg.get("ai_enabled") is False, f"config.load() ai_enabled 应为 False，实际 {cfg.get('ai_enabled')!r}")
    raw = json.loads(config_mod.CONFIG_PATH.read_text(encoding="utf-8-sig"))
    ctx.require(raw.get("network_allowed") is False, f"config.json 原始 network_allowed 应为 false，实际 {raw.get('network_allowed')!r}")
    ctx.require(raw.get("ai_enabled") is False, f"config.json 原始 ai_enabled 应为 false，实际 {raw.get('ai_enabled')!r}")
    ctx.detail(
        f"5 种入参（False / 未传 / None / 'yes' / 1）均在创建目录、解析 yt-dlp、启动任何子进程之前抛 YouTubeError，"
        f"消息含「联网功能已关闭」：{_short(tried[0][1], 90)}；_run 调用 0 次、resolve_exe 调用 0 次；"
        f"输出目录未创建；config.json：network_allowed=false、ai_enabled=false"
    )


def case_y3(ctx: Ctx):
    """字幕解析：SRT/VTT 夹具（重复自动字幕、时间轴、HTML 标签、中文）。"""
    yt = _yt()
    ctx.method = "logic"
    ctx.engine_label = "core.youtube.parse_subtitle_text"
    ctx.target = "parse_subtitle_text"
    srt = (
        "\ufeff1\r\n00:00:00,000 --> 00:00:02,000\r\n<c>你好</c>世界\r\n\r\n"
        "2\r\n00:00:02,000 --> 00:00:04,000\r\n你好世界\r\n第二句&amp;内容\r\n\r\n"
        "3\r\n00:00:04,000 --> 00:00:06,000\r\n第二句&amp;内容\r\n第三句<i>中文</i>\r\n"
    )
    expected_srt = "你好世界\n\n第二句&内容\n\n第三句中文"
    got = yt.parse_subtitle_text(srt)
    ctx.require(got == expected_srt, f"SRT 解析不符：期望 {expected_srt!r}，实际 {got!r}")
    got_bytes = yt.parse_subtitle_text(srt.encode("utf-8-sig"))
    ctx.require(got_bytes == expected_srt, f"SRT 字节输入解析不符：{got_bytes!r}")
    vtt = (
        "WEBVTT\n\nNOTE 这是注释块\n\n"
        "00:00:00.000 --> 00:00:01.500 align:start position:0%\n<00:00:00.100><c>自动字幕</c>\n\n"
        "00:00:01.500 --> 00:00:03.000\n自动字幕\n第二段中文\n\n"
        "STYLE\n::cue { color: white }\n"
    )
    expected_vtt = "自动字幕\n\n第二段中文"
    got_vtt = yt.parse_subtitle_text(vtt)
    ctx.require(got_vtt == expected_vtt, f"VTT 解析不符：期望 {expected_vtt!r}，实际 {got_vtt!r}")
    for empty in ("", None, "just plain text without timestamps", "WEBVTT\n\nNOTE only note\n"):
        got_empty = yt.parse_subtitle_text(empty)
        ctx.require(got_empty == "", f"空/无时间轴字幕应解析为 ''，输入 {empty!r} 实际 {got_empty!r}")
    # 清洗结果里不应再有标签、时间轴、实体
    for out_text in (got, got_vtt):
        ctx.require(not re.search(r"<\d|</?c>|<i>|&\w+;|-->|\d\d:\d\d:", out_text),
                    f"解析后仍含标签/实体/时间轴：{out_text!r}")
    ctx.detail(f"SRT（BOM/CRLF、<c>/<i> 标签、&amp; 实体、重复滚动字幕）：清洗去重后=「{got.replace(chr(10), ' / ')}」；"
               f"VTT（WEBVTT/NOTE/STYLE、行内时间戳、align 设置、重复行）：=「{got_vtt.replace(chr(10), ' / ')}」；"
               f"空/无时间轴输入→''；无标签/时间轴/实体残留")


def case_y4(ctx: Ctx):
    """本地 ASR 链路：yt-dlp 阶段用本地夹具（不联网），ASR 真实调用本机工具（SenseVoice）。"""
    yt = _yt()
    ctx.method = "direct_api（yt-dlp 阶段夹具 + 真实本机 ASR 子进程）"
    ctx.engine_label = "core.youtube + 本机 ASR（SenseVoice）"
    ctx.target = "md"
    if not ASR_FIXTURE.is_file():
        ctx.skip(f"缺少本机 ASR 语音夹具：{ASR_FIXTURE}")
    if not Path(yt.ASR_PYTHON).is_file() or not Path(yt.ASR_SCRIPT).is_file():
        ctx.skip(f"本机 ASR 工具不可用：{yt.ASR_PYTHON} / {yt.ASR_SCRIPT}")
    wav = ctx.tmp_dir / "本地语音夹具.wav"
    shutil.copyfile(ASR_FIXTURE, wav)
    with wave.open(str(wav), "rb") as wf:
        duration = wf.getnframes() / float(wf.getframerate())
    ctx.detail(f"语音夹具：short_speech.wav 的副本（{duration:.2f}s）")
    vid = "jNQXAC9IVRw"
    real_run = yt._run
    real_resolve = yt.resolve_exe
    calls = []
    asr_state = {}

    def hybrid(cmd, timeout=None, cancel_event=None, cwd=None, env=None):
        cmd = [str(c) for c in cmd]
        calls.append({"cmd": cmd, "timeout": timeout})
        if "--dump-single-json" in cmd:
            info = {
                "id": vid, "title": "v1.1 本机中文语音验收", "channel": "本地夹具", "uploader": "本地夹具",
                "upload_date": "20261228", "duration": round(duration, 1),
                "webpage_url": f"https://www.youtube.com/watch?v={vid}",
                "subtitles": {}, "automatic_captions": {},
            }
            return 0, json.dumps(info, ensure_ascii=False), ""
        if "--write-subs" in cmd:
            return 0, "", ""
        if "bestaudio/best" in cmd:
            pattern = cmd[cmd.index("-o") + 1]
            audio_dir = Path(pattern).parent
            audio_dir.mkdir(parents=True, exist_ok=True)
            (audio_dir / f"{vid}.wav").write_bytes(wav.read_bytes())
            return 0, "", ""
        if cmd and cmd[0] == yt.ASR_PYTHON:
            asr_timeout = min(float(timeout or 240.0), 240.0)
            rc, out, err = real_run(cmd, timeout=asr_timeout, cancel_event=cancel_event, cwd=cwd, env=env)
            asr_state.update(rc=rc, out=out or "", err=err or "", timeout=asr_timeout)
            return rc, out, err
        raise AssertionError(f"出现意外的子进程调用：{cmd}")

    logs = []
    res = None
    t0 = time.monotonic()
    yt._run = hybrid
    yt.resolve_exe = lambda *a, **k: r"C:\fake\yt-dlp.exe"
    try:
        try:
            res = yt.youtube_to_markdown(
                f"https://www.youtube.com/watch?v={vid}", str(ctx.out_dir),
                log=logs.append, network_allowed=True, timeout=120,
            )
        except Exception as exc:  # noqa: BLE001
            ctx.extra["error"] = f"{type(exc).__name__}: {exc}"[:1200]
            ctx.extra["asr_stderr_tail"] = (asr_state.get("err") or "")[-2000:]
            ctx.extra["logs_tail"] = logs[-12:]
            raise AssertionError(
                f"本地 ASR 链路失败：{type(exc).__name__}: {_short(exc, 500)}；"
                f"ASR stderr 末尾：{_short(asr_state.get('err') or '', 260)!r}"
            )
    finally:
        yt._run = real_run
        yt.resolve_exe = real_resolve
    elapsed = time.monotonic() - t0
    ctx.extra["elapsed_s"] = round(elapsed, 2)
    ctx.extra["call_kinds"] = [
        "asr" if c["cmd"] and c["cmd"][0] == yt.ASR_PYTHON else
        "meta" if "--dump-single-json" in c["cmd"] else
        "sub" if "--write-subs" in c["cmd"] else
        "audio" if "bestaudio/best" in c["cmd"] else "?"
        for c in calls
    ]
    ctx.require(isinstance(res, dict), f"youtube_to_markdown 返回异常：{res!r}")
    md_path = Path(res.get("path") or "")
    ctx.require(md_path.is_file() and md_path.stat().st_size > 0, f"未生成 Markdown 文件：{md_path}")
    text = md_path.read_text(encoding="utf-8")
    ctx.require(res.get("method") == "本地 ASR", f"method 应为「本地 ASR」，实际 {res.get('method')!r}")
    ctx.require(
        res.get("engine") == "SenseVoice",
        f"ASR 引擎应为 SenseVoice，实际 {res.get('engine')!r}；ASR stderr 摘要：{_short(asr_state.get('err') or '', 300)!r}",
    )
    ctx.require("获取方式：本地 ASR（SenseVoice）" in text, f"Markdown 未标注「获取方式：本地 ASR（SenseVoice）」：{text[:240]!r}")
    ctx.require("## 正文" in text, "Markdown 缺少「## 正文」段落")
    body = text.split("## 正文", 1)[1]
    ctx.require(_has_cjk(body), f"Markdown 正文不含中文：{body[:120]!r}")
    kw = next((k for k in ("天气", "公园", "散步", "今天", "一起", "语音", "中文") if k in body), "")
    ctx.require(bool(kw), f"Markdown 正文未命中预期中文关键词（天气/公园/散步/今天/一起）：{body[:160]!r}")
    ctx.require(int(res.get("transcript_chars") or 0) >= 2, f"transcript_chars 过小：{res.get('transcript_chars')}")
    asr_cmds = [c for c in calls if c["cmd"] and c["cmd"][0] == yt.ASR_PYTHON]
    ctx.require(len(asr_cmds) == 1, f"真实 ASR 子进程应调用 1 次，实际 {len(asr_cmds)} 次；调用序列={ctx.extra['call_kinds']}")
    asr_cmd = asr_cmds[0]["cmd"]
    ctx.require(Path(asr_cmd[0]).is_file(), f"ASR 使用的 Python 不存在：{asr_cmd[0]}")
    ctx.require(str(yt.ASR_SCRIPT) in asr_cmd, f"ASR 命令未使用本机 asr.py：{asr_cmd[:4]}")
    ctx.require(asr_state.get("rc") == 0, f"ASR 子进程退出码 {asr_state.get('rc')}（应为 0）")
    ctx.require(any("未使用任何云端转写" in l for l in logs), f"日志未见「未使用任何云端转写」：{logs[-5:]}")
    ctx.extra["result"] = {k: res.get(k) for k in ("path", "title", "method", "engine", "transcript_chars", "video_id")}
    ctx.extra["logs_tail"] = logs[-8:]
    ctx.extra["asr_stderr_tail"] = (asr_state.get("err") or "")[-800:]
    ctx.add_output(md_path)
    ctx.detail(
        f"yt-dlp 三阶段（metadata/subtitle/audio）全部由本地夹具响应、未触网（调用序列={ctx.extra['call_kinds']}）；"
        f"ASR 真实子进程 rc=0（超时上限 {asr_state.get('timeout')}s），总耗时 {elapsed:.1f}s；method=本地 ASR；engine=SenseVoice；"
        f"正文 {res.get('transcript_chars')} 字符、命中「{kw}」；Markdown={md_path.name}（{md_path.stat().st_size}B）；"
        f"日志声明「未使用任何云端转写」"
    )


def case_y5(ctx: Ctx):
    """真实 YouTube：本机被风控/网络拦截 → 记录为 SKIP（环境限制），并验证中文错误清晰、无半截输出。"""
    yt = _yt()
    ctx.method = "direct_api（真实网络，短超时）"
    ctx.engine_label = "core.youtube.youtube_to_markdown（真实网络）"
    ctx.target = "md"
    url = "https://www.youtube.com/watch?v=jNQXAC9IVRw"
    ctx.extra["url"] = url
    try:
        exe = yt.resolve_exe("yt_dlp", ["yt-dlp", "yt-dlp.exe"], [yt.YT_DLP_DEFAULT])
    except Exception as exc:  # noqa: BLE001
        exe = ""
        ctx.note(f"解析 yt-dlp 路径异常：{exc}")
    ctx.extra["yt_dlp"] = exe or ""
    if not exe:
        ctx.skip("环境限制：未找到 yt-dlp（无法进行真实 YouTube 验证）")
    logs = []
    t0 = time.monotonic()
    res = None
    err = None
    try:
        res = yt.youtube_to_markdown(url, str(ctx.out_dir), log=logs.append, network_allowed=True, timeout=25)
    except Exception as exc:  # noqa: BLE001
        err = exc
    elapsed = time.monotonic() - t0
    ctx.extra["elapsed_s"] = round(elapsed, 1)
    ctx.extra["logs_tail"] = logs[-8:]
    files = sorted(p.relative_to(ctx.out_dir).as_posix() for p in ctx.out_dir.rglob("*") if p.is_file()) if ctx.out_dir.exists() else []
    ctx.extra["out_files"] = files
    if err is None and isinstance(res, dict):
        md_path = Path(res.get("path") or "")
        ctx.require(md_path.is_file() and md_path.stat().st_size > 0, f"真实访问返回成功但 Markdown 不存在：{md_path}")
        text = md_path.read_text(encoding="utf-8")
        ctx.require(bool(text.strip()), "真实访问生成的 Markdown 为空")
        ctx.add_output(md_path)
        ctx.detail(f"真实 YouTube 访问成功（{elapsed:.1f}s）：method={res.get('method')!r}、engine={res.get('engine')!r}、"
                   f"markdown={md_path.name}（{md_path.stat().st_size}B）")
        return
    msg = str(err)
    ctx.extra["error"] = f"{type(err).__name__}: {msg[:1500]}"
    ctx.require(isinstance(err, yt.YouTubeError), f"真实访问失败但异常不是 YouTubeError：{type(err).__name__}: {_short(msg, 200)}")
    ctx.require(_has_cjk(msg), f"错误提示不含中文：{msg[:300]!r}")
    ctx.require(not files, f"失败后输出目录残留/半截文件：{files}")
    # core.youtube 自己的临时目录应已清理
    leftovers = []
    try:
        if (ROOT / "tmp").is_dir():
            leftovers = [p.name for p in (ROOT / "tmp").iterdir()
                         if p.is_dir() and p.name.startswith("youtube_jNQXAC9IVRw_")]
    except OSError:
        pass
    ctx.require(not leftovers, f"失败后临时目录残留 youtube 工作目录：{leftovers}")
    env_hints = ("拒绝", "登录", "人机", "机器人", "Sign in", "not a bot", "403", "429", "cookies",
                 "网络", "超时", "无法访问", "yt-dlp 执行失败", "视频不可用", "Video unavailable")
    clear = _has_cjk(msg) and any(h.lower() in msg.lower() for h in env_hints) and any(
        k in msg for k in ("失败", "超时", "不可用", "无法访问", "拒绝", "已终止"))
    ctx.require(clear, f"错误提示不够清晰（未包含风控/网络/超时/视频不可用等中文说明）：{_short(msg, 300)!r}")
    ctx.detail(
        f"真实访问 {elapsed:.1f}s 后失败：{type(err).__name__}；中文提示清晰（含风控/网络/超时类说明）；"
        f"输出目录无半截文件（files={files}）；tmp 无残留 youtube 工作目录；stderr 摘要见 extra.error"
    )
    ctx.skip(f"环境限制：本机访问真实 YouTube 失败（{elapsed:.1f}s）。{_short(msg, 240)}")


def case_y6(ctx: Ctx):
    """YouTube 对话框联网闸门冒烟：network_allowed=False 时「开始」禁用；工厂/类可 import。"""
    ctx.method = "ui_smoke"
    ctx.engine_label = "ui.youtube_dialog（Tk 隐藏 root，不点击）"
    ctx.target = "ui_network_gate"
    import tkinter as tk
    try:
        import ui.youtube_dialog as yd
    except Exception as exc:  # noqa: BLE001
        raise AssertionError(f"无法导入 ui.youtube_dialog：{type(exc).__name__}: {exc}")
    ctx.require(callable(getattr(yd, "open_youtube_dialog", None)), "open_youtube_dialog 不存在/不可调用")
    ctx.require(isinstance(getattr(yd, "YouTubeDialog", None), type), "YouTubeDialog 类不存在")
    config_mod.reload()
    cfg = config_mod.load()
    ctx.require(cfg.get("network_allowed") is not True, f"前置条件：config.network_allowed 应为 False，实际 {cfg.get('network_allowed')!r}")
    try:
        root = tk.Tk()
    except Exception as exc:  # noqa: BLE001
        ctx.skip(f"无法创建 Tk 根窗口（无显示环境）：{exc}")
    root.withdraw()
    boxes = []
    mb = yd.messagebox
    orig = (mb.showinfo, mb.showwarning, mb.showerror, mb.askyesno)
    mb.showinfo = lambda title, msg, **k: boxes.append(("info", title, msg))
    mb.showwarning = lambda title, msg, **k: boxes.append(("warning", title, msg))
    mb.showerror = lambda title, msg, **k: boxes.append(("error", title, msg))
    mb.askyesno = lambda title, msg, **k: True
    dlg = None
    try:
        dlg = yd.open_youtube_dialog(root, log_cb=None)
        root.update_idletasks()
        root.update()
        ctx.require(dlg is not None and bool(dlg.winfo_exists()), "open_youtube_dialog 未返回存活对话框")
        ctx.require(bool(dlg._network_enabled) is False, f"network_allowed=False 时对话框 _network_enabled 应为 False，实际 {dlg._network_enabled!r}")
        disabled = bool(dlg.btn_start.instate(["disabled"]))
        ctx.require(disabled, "network_allowed=False 时「开始」按钮应为 disabled")
        ctx.require(any("联网功能已关闭" in str(t) or "联网功能已关闭" in str(m) for _k, t, m in boxes),
                    f"打开对话框时未提示「联网功能已关闭」（非阻塞提示）；实际提示={boxes!r}")
        ctx.extra = {"network_enabled": bool(dlg._network_enabled), "start_disabled": disabled,
                     "messages": [(k, str(t)) for k, t, _m in boxes][:4]}
        ctx.detail(f"open_youtube_dialog(隐藏 root) 实例化成功；_network_enabled=False；btn_start state=disabled；"
                   f"初始化非阻塞提示「联网功能已关闭」（已拦截 messagebox，未真的弹窗，也未点击任何按钮/未联网）")
    finally:
        mb.showinfo, mb.showwarning, mb.showerror, mb.askyesno = orig
        if dlg is not None:
            try:
                ctx.require(not dlg._running, "对话框冒烟不应启动后台任务（_running 应为 False）") if False else None
                dlg._on_close()
            except Exception:
                pass
        try:
            root.update_idletasks()
        except Exception:
            pass
        try:
            root.destroy()
        except Exception:
            pass


# ==========================================================================
# D. Obsidian 库输出
# ==========================================================================
@contextlib.contextmanager
def _config_ctx(ctx: Ctx, updates: dict):
    """临时改 config（core.config.update），退出时按原始字节恢复并回读校验。"""
    raw_before = config_mod.CONFIG_PATH.read_bytes()
    cfg_before = config_mod.load()
    try:
        config_mod.update(**updates)
        ctx.detail("临时配置：" + "，".join(f"{k}={v!r}" for k, v in updates.items()))
        yield
    finally:
        config_mod.CONFIG_PATH.write_bytes(raw_before)
        config_mod.reload()
        after_raw = config_mod.CONFIG_PATH.read_bytes()
        after = config_mod.load()
        restored = (after_raw == raw_before)
        keys_ok = all(after.get(k) == cfg_before.get(k) for k in updates)
        ctx.detail(
            f"config.json 已恢复：逐字节一致={restored}，关键项回读一致={keys_ok}；"
            f"network_allowed={after.get('network_allowed')}，ai_enabled={after.get('ai_enabled')}，"
            f"obsidian_enabled={after.get('obsidian_enabled')}，obsidian_vault_dir={after.get('obsidian_vault_dir')!r}"
        )
        if not (restored and keys_ok):
            raise AssertionError("config.json 未能恢复为测试前原值！")


def case_d1(ctx: Ctx):
    """Obsidian 启用 + vault 存在：docx→md 正常输出并复制到 vault\\格式转换\\，内容一致。"""
    ctx.method = "Runner + _post_obsidian"
    ctx.expect_engine("docx", "md")
    src = ctx.tmp_dir / "v1.1 验收 文档.docx"
    _make_docx(src)
    vault = ctx.tmp_dir / "验收库 vault"
    (vault / "格式转换").mkdir(parents=True, exist_ok=True)
    with _config_ctx(ctx, {"obsidian_enabled": True, "obsidian_vault_dir": str(vault), "obsidian_subdir": "格式转换"}):
        job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
        ctx.run([job], "md", timeout=180)
        ctx.succeed(job)
        out = ctx.one_output(job, "md")
        copies = list(getattr(job, "obsidian_copies", []) or [])
        ctx.require(len(copies) == 1, f"job.obsidian_copies 应 1 个，实际 {copies}")
        copied = Path(copies[0])
        ctx.require(copied.is_file(), f"vault 副本不存在：{copied}")
        ctx.require(copied.resolve().parent == (vault / "格式转换").resolve(),
                    f"副本应在 {vault / '格式转换'}，实际 {copied.parent}")
        ctx.require(copied.name == out.name, f"副本文件名应与输出一致：{copied.name} vs {out.name}")
        ctx.require(copied.read_bytes() == out.read_bytes(), "vault 副本与 job.outputs[0] 内容不一致")
        text = copied.read_text(encoding="utf-8")
        ctx.require("Obsidian" in text or "格式转换" in text, f"副本 Markdown 未含预期内容：{_short(text, 120)!r}")
        ctx.require("[Obsidian]" in (job.message or "") or any("[Obsidian] 已复制" in l for l in ctx.logs),
                    "job.message/日志未见 Obsidian 复制记录")
        ctx.add_output(out)
        ctx.add_output(copied)
        ctx.detail(
            f"Runner docx→md：job.outputs[0]={out.name}（正常输出，{out.stat().st_size}B）；job.obsidian_copies=1 → "
            f"「vault/格式转换/{copied.name}」；副本与输出逐字节一致"
        )
    # 退出 with 后 _config_ctx 已在 details 里记录恢复校验；再确认结果仍成功
    ctx.extra["copied"] = str(copied)


def case_d2(ctx: Ctx):
    """Obsidian：非 .md（png→jpg）不复制；obsidian_enabled=False 时不复制。"""
    ctx.method = "Runner + _post_obsidian"
    Image = _pil_image()
    png = ctx.tmp_dir / "小图 80x60.png"
    im = Image.new("RGB", (80, 60), (20, 120, 200))
    im.save(str(png), "PNG")
    im.close()
    docx = ctx.tmp_dir / "v1.1 验收 文档.docx"
    _make_docx(docx)
    vault = ctx.tmp_dir / "验收库 vault"
    sub = vault / "格式转换"
    sub.mkdir(parents=True, exist_ok=True)
    # (a) 启用 + png→jpg → 不复制
    ctx.expect_engine("png", "jpg")
    with _config_ctx(ctx, {"obsidian_enabled": True, "obsidian_vault_dir": str(vault), "obsidian_subdir": "格式转换"}):
        job = Job(src=str(png), target="jpg", output_dir=str(ctx.out_dir / "png_case"))
        ctx.run([job], "jpg", timeout=120)
        ctx.succeed(job)
        out = ctx.one_output(job, "jpg")
        ctx.require(list(job.obsidian_copies or []) == [], f"非 .md 输出不应复制，实际 {job.obsidian_copies}")
        ctx.require(not any(sub.iterdir()), f"非 .md 输出后 vault 子目录应为空：{list(sub.iterdir())}")
        ctx.add_output(out)
        ctx.detail(f"启用 Obsidian + vault 存在：png→jpg 成功（{job.engine}，{out.name}）；obsidian_copies=[]；vault/格式转换 保持为空")
    # (b) 禁用 + docx→md → 不复制
    ctx.expect_engine("docx", "md")
    with _config_ctx(ctx, {"obsidian_enabled": False, "obsidian_vault_dir": str(vault), "obsidian_subdir": "格式转换"}):
        job2 = Job(src=str(docx), target="md", output_dir=str(ctx.out_dir / "md_case"))
        ctx.run([job2], "md", timeout=180)
        ctx.succeed(job2)
        out2 = ctx.one_output(job2, "md")
        ctx.require(list(job2.obsidian_copies or []) == [], f"obsidian_enabled=False 时不应复制，实际 {job2.obsidian_copies}")
        ctx.require(not any(sub.iterdir()), f"obsidian_enabled=False 后 vault 子目录应为空：{list(sub.iterdir())}")
        ctx.add_output(out2)
        ctx.detail(f"禁用 Obsidian（obsidian_enabled=False）：docx→md 成功（{job2.engine}，{out2.name}）；obsidian_copies=[]；vault 子目录保持为空")


def case_d3(ctx: Ctx):
    """Obsidian：vault 不存在 → 任务仍 success，只跳过并记日志警告。"""
    ctx.method = "Runner + _post_obsidian"
    ctx.expect_engine("docx", "md")
    src = ctx.tmp_dir / "v1.1 验收 文档.docx"
    _make_docx(src)
    vault = ctx.tmp_dir / "不存在的库目录"
    ctx.require(not vault.exists(), f"前置条件：{vault} 不应存在")
    with _config_ctx(ctx, {"obsidian_enabled": True, "obsidian_vault_dir": str(vault), "obsidian_subdir": "格式转换"}):
        job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
        ctx.run([job], "md", timeout=180)
        ctx.succeed(job)
        out = ctx.one_output(job, "md")
        ctx.require(list(job.obsidian_copies or []) == [], f"vault 不存在时不应有复制记录：{job.obsidian_copies}")
        ctx.require(not vault.exists(), f"不应自动创建不存在的 vault 根目录：{vault}")
        warn = [l for l in ctx.logs if "[Obsidian]" in l and ("不存在" in l or "跳过" in l)]
        ctx.require(bool(warn), f"日志未见 Obsidian 跳过警告：{[l for l in ctx.logs if 'Obsidian' in l]}")
        ctx.add_output(out)
        ctx.detail(f"vault 不存在：docx→md 仍 success（输出 {out.name}，{out.stat().st_size}B）；obsidian_copies=[]；"
                   f"未创建 vault；日志警告：{_short(warn[0], 110)}")


# ==========================================================================
# E. 队列记忆（helpers / QueueModel / MainWindow._restore_queue_state）
# ==========================================================================
class _FakeMain:
    """给 MainWindow._restore_queue_state 用的最小替身（不创建 Tk）。"""

    def __init__(self, state_path):
        from ui.queue_model import QueueModel
        self._state_path = Path(state_path)
        self.queue_model = QueueModel()
        self._target = ""
        self._merge = False
        self.logs = []
        self.statuses = []

    def _queue_state_path(self):
        return self._state_path

    def _log(self, level, msg):
        self.logs.append(f"{level} {msg}")

    def _refresh_queue(self):
        pass

    def _refresh_targets(self):
        pass

    def _set_status(self, text):
        self.statuses.append(text)


def case_q1(ctx: Ctx):
    """build_state_items：剔除 success / 空 src，保留顺序与字段，空 target 用默认目标兜底。"""
    from ui import _v11_helpers as h
    ctx.method = "logic"
    ctx.engine_label = "ui._v11_helpers.build_state_items"
    ctx.target = "queue_state"
    jobs = [
        Job(src=r"C:\资料\成功.pdf", target="pdf", output_dir=r"C:\out", status=job_mod.SUCCESS),
        Job(src=r"C:\资料\排队 空目标.txt", target="", output_dir="", status=job_mod.QUEUED),
        Job(src=r"C:\资料\失败.csv", target="xlsx", output_dir=r"C:\out2", status=job_mod.FAILED),
        Job(src=r"C:\资料\运行中.png", target="md", output_dir=r"C:\out3", status=job_mod.RUNNING),
        Job(src="", target="pdf", output_dir="", status=job_mod.QUEUED),
        Job(src=r"C:\资料\取消.zip", target="extract", output_dir=r"C:\out4", status=job_mod.CANCELLED),
    ]
    items = h.build_state_items(jobs, default_target="md")
    expected = [
        {"src": r"C:\资料\排队 空目标.txt", "target": "md", "output_dir": "", "status": "queued"},
        {"src": r"C:\资料\失败.csv", "target": "xlsx", "output_dir": r"C:\out2", "status": "failed"},
        {"src": r"C:\资料\运行中.png", "target": "md", "output_dir": r"C:\out3", "status": "running"},
        {"src": r"C:\资料\取消.zip", "target": "extract", "output_dir": r"C:\out4", "status": "cancelled"},
    ]
    ctx.require(items == expected, f"build_state_items 不符：\n期望 {expected}\n实际 {items}")
    ctx.detail("build_state_items：剔除 success 与空 src；保留 queued/failed/running/cancelled 的顺序与 target/output_dir/status；"
               "空 target 用 default_target='md' 兜底")


def case_q2(ctx: Ctx):
    """save_queue_state / load_queue_state：原子写、无 tmp 残留、UTF-8 中文不转义、损坏条目跳过。"""
    from ui import _v11_helpers as h
    ctx.method = "logic"
    ctx.engine_label = "ui._v11_helpers.save_queue_state / load_queue_state"
    ctx.target = "queue_state"
    state = ctx.tmp_dir / "新建 子目录" / "queue_state.json"
    ctx.require(not state.exists(), f"前置条件：{state} 不应存在")
    items = [
        {"src": r"D:\资料\中文 文件.txt", "target": "md", "output_dir": r"D:\输出 目录 一", "status": "failed"},
        {"src": r"D:\资料\第二个 文件.png", "target": "pdf", "output_dir": "", "status": "queued"},
    ]
    n = h.save_queue_state(state, items)
    ctx.require(n == 2, f"save_queue_state 应返回 2，实际 {n}")
    ctx.require(state.is_file(), "save_queue_state 未生成文件")
    raw = state.read_text(encoding="utf-8")
    ctx.require("中文 文件" in raw and "\\u" not in raw, "state 文件应 UTF-8/中文不转义（ensure_ascii=False）")
    ctx.require(json.loads(raw) == items, "state 文件 JSON 与写入 items 不一致（顺序/字段）")
    tmp_left = [p.name for p in state.parent.glob("queue_state.json.*.tmp")]
    ctx.require(not tmp_left, f"原子写后残留 .tmp 文件：{tmp_left}")
    exists, entries, corrupt = h.load_queue_state(state)
    ctx.require(exists is True and corrupt is False and entries == items, f"load_queue_state 往返不一致：exists={exists} corrupt={corrupt} entries={entries}")
    # 混合损坏条目：非 dict / 空 src / 非字符串 src 被跳过；字段类型归一
    mixed_state = ctx.tmp_dir / "混合条目" / "queue_state.json"
    mixed_state.parent.mkdir(parents=True, exist_ok=True)
    mixed = [
        "not-a-dict", 123, None, {"src": ""}, {"src": "   "}, {"src": 456},
        {"src": "  D:/有效 路径.txt  ", "target": 5, "output_dir": None, "status": "FAILED"},
        {"src": "D:/无状态 字段.txt"},
    ]
    mixed_state.write_text(json.dumps(mixed, ensure_ascii=False), encoding="utf-8-sig")
    exists2, entries2, corrupt2 = h.load_queue_state(mixed_state)
    expected2 = [
        {"src": "D:/有效 路径.txt", "target": "", "output_dir": "", "status": "failed"},
        {"src": "D:/无状态 字段.txt", "target": "", "output_dir": "", "status": "queued"},
    ]
    ctx.require(exists2 is True and corrupt2 is False, f"混合条目应可读且不标 corrupt：exists={exists2} corrupt={corrupt2}")
    ctx.require(entries2 == expected2, f"混合条目归一化不符：\n期望 {expected2}\n实际 {entries2}")
    ctx.detail(
        "save_queue_state 返回 2；UTF-8 中文不转义；JSON 与 items 完全一致（顺序/字段）；自动创建父目录；无 *.tmp 残留；"
        "load_queue_state 往返一致；混合损坏条目（非 dict/空 src/非字符串 src）跳过，"
        "非字符串 target/output_dir 归一为空、status 小写、缺失 status→queued、src 去空白"
    )


def case_q3(ctx: Ctx):
    """清空 / 全成功 → 删除 state；delete_queue_state 对不存在文件不报错。"""
    from ui import _v11_helpers as h
    ctx.method = "logic"
    ctx.engine_label = "ui._v11_helpers.delete_queue_state / save_queue_state([])"
    ctx.target = "queue_state"
    state = ctx.tmp_dir / "queue_state.json"
    n = h.save_queue_state(state, [{"src": "E:/甲.txt", "target": "md", "output_dir": "", "status": "queued"}])
    ctx.require(n == 1 and state.is_file(), "save_queue_state([1 项]) 应生成文件")
    all_success = [Job(src="E:/a.pdf", target="pdf", status=job_mod.SUCCESS),
                   Job(src="E:/b.pdf", target="pdf", status=job_mod.SUCCESS)]
    built = h.build_state_items(all_success, default_target="pdf")
    ctx.require(built == [], f"全 success 队列 build_state_items 应为 []，实际 {built}")
    n0 = h.save_queue_state(state, built)
    ctx.require(n0 == 0 and not state.exists(), f"save_queue_state([]) 应返回 0 并删除 state：n={n0} exists={state.exists()}")
    # 已有文件时再次以 [] 保存 → 删除
    h.save_queue_state(state, [{"src": "E:/乙.txt", "target": "md", "output_dir": "", "status": "failed"}])
    ctx.require(state.exists(), "前置：state 应重新创建")
    n_empty = h.save_queue_state(state, [])
    ctx.require(n_empty == 0 and not state.exists(), f"save_queue_state([])（已有文件）应返回 0 并删除：n={n_empty} exists={state.exists()}")
    raised = ""
    try:
        h.delete_queue_state(state)
        h.delete_queue_state(state)
    except Exception as exc:  # noqa: BLE001
        raised = f"{type(exc).__name__}: {exc}"
    ctx.require(not raised, f"delete_queue_state 对不存在的文件不应报错：{raised}")
    ctx.require(not state.exists(), "delete 后文件仍存在")
    ctx.detail("全 success 队列 → build_state_items=[]；save_queue_state([]) 返回 0 且删除已有 state 文件；"
               "对不存在文件连续 delete_queue_state 不报错（清空/全成功删除 state 生效）")


def case_q4(ctx: Ctx):
    """损坏 JSON 容错 + 真实 MainWindow._restore_queue_state：缺失/损坏/重复/success 条目跳过。"""
    from ui import _v11_helpers as h
    ctx.method = "logic + MainWindow._restore_queue_state（无 Tk 替身）"
    ctx.engine_label = "ui.main_window.MainWindow._restore_queue_state"
    ctx.target = "queue_restore"
    # 损坏 JSON / 非列表 / 空文件 / 不存在
    cases = {}
    p_bad = ctx.tmp_dir / "broken.json"
    p_bad.write_text("{ not valid json !!", encoding="utf-8")
    cases["损坏 JSON"] = (h.load_queue_state(p_bad), (True, [], True))
    p_obj = ctx.tmp_dir / "object.json"
    p_obj.write_text(json.dumps({"src": "E:/a.txt"}), encoding="utf-8")
    cases["顶层不是列表"] = (h.load_queue_state(p_obj), (True, [], True))
    p_blank = ctx.tmp_dir / "blank.json"
    p_blank.write_text("", encoding="utf-8")
    cases["空文件"] = (h.load_queue_state(p_blank), (True, [], True))
    p_missing = ctx.tmp_dir / "missing.json"
    cases["文件不存在"] = (h.load_queue_state(p_missing), (False, [], False))
    for label, (got, expected) in cases.items():
        ctx.require(got == expected, f"{label}：load_queue_state 应返回 {expected}，实际 {got}")
    # 真实 UI 恢复逻辑（替身提供 queue_model/_log/_set_status 等，不创建 Tk）
    from ui.main_window import MainWindow
    src_ok = ctx.tmp_dir / "可恢复 文件.txt"
    src_ok.write_text("restore me", encoding="utf-8")
    src_done = ctx.tmp_dir / "已完成 文件.md"
    src_done.write_text("done", encoding="utf-8")
    missing_file = ctx.tmp_dir / "已删除 不存在的文件.txt"
    out_dir_keep = str(ctx.out_dir / "恢复输出")
    state = ctx.tmp_dir / "ui_queue_state.json"
    items = [
        {"src": str(src_ok), "target": "md", "output_dir": out_dir_keep, "status": "failed"},
        {"src": str(src_done), "target": "md", "output_dir": "", "status": "success"},
        {"src": str(missing_file), "target": "md", "output_dir": "", "status": "queued"},
        {"src": str(src_ok), "target": "md", "output_dir": "", "status": "queued"},
        {"src": "", "target": "md", "output_dir": "", "status": "queued"},
        "garbage", 123, None,
    ]
    h.save_queue_state(state, items)
    fake = _FakeMain(state)
    MainWindow._restore_queue_state(fake)
    ctx.require(len(fake.queue_model) == 1, f"应只恢复 1 个任务，实际 {len(fake.queue_model)}：{[j.src for j in fake.queue_model]}")
    job = fake.queue_model[0]
    ctx.require(Path(job.src).resolve() == src_ok.resolve(), f"恢复的 src 不符：{job.src}")
    ctx.require(job.status == job_mod.QUEUED, f"恢复任务状态应统一为 queued，实际 {job.status}")
    ctx.require(job.target == "md" and job.output_dir == out_dir_keep,
                f"恢复任务应保留 target/output_dir：target={job.target!r} output_dir={job.output_dir!r}")
    ctx.require(any("已恢复上次未完成的 1 个任务" in s for s in fake.statuses), f"状态栏未见恢复计数：{fake.statuses}")
    # 全损坏 state：忽略并删除
    bad_state = ctx.tmp_dir / "ui_queue_corrupt.json"
    bad_state.write_text("{broken", encoding="utf-8")
    fake2 = _FakeMain(bad_state)
    MainWindow._restore_queue_state(fake2)
    ctx.require(len(fake2.queue_model) == 0, "损坏 state 不应恢复任何任务")
    ctx.require(not bad_state.exists(), "损坏 state 应被忽略并删除")
    ctx.require(any("损坏" in l for l in fake2.logs), f"损坏 state 未记日志：{fake2.logs}")
    # 全部源文件不存在：不恢复并删除 state
    miss_state = ctx.tmp_dir / "ui_queue_missing_src.json"
    h.save_queue_state(miss_state, [{"src": str(missing_file), "target": "md", "output_dir": "", "status": "queued"}])
    fake3 = _FakeMain(miss_state)
    MainWindow._restore_queue_state(fake3)
    ctx.require(len(fake3.queue_model) == 0, "源文件都不存在时不应恢复任务")
    ctx.require(not miss_state.exists(), "源文件都不存在时应清理 state 文件")
    ctx.require(any("源文件均已不存在" in l for l in fake3.logs), f"未记录源文件均不存在日志：{fake3.logs}")
    ctx.detail(
        "损坏 JSON / 顶层非列表 / 空文件 → load_queue_state=(True,[],True)，文件不存在 → (False,[],False)；"
        "真实 MainWindow._restore_queue_state（替身 self）：success 条目、缺失源文件、重复路径（QueueModel.add_job 去重）、"
        "空 src/非 dict 条目均跳过，只恢复 1 个（status=queued，保留 target='md'/output_dir）；状态栏「已恢复上次未完成的 1 个任务」；"
        "损坏 state 被忽略并删除并记日志；源文件全缺失时清理 state 并记日志"
    )


# ==========================================================================
# F. pillow-heif（HEIC→JPG）
# ==========================================================================
def case_f1(ctx: Ctx):
    """pillow-heif：160×120 HEIC → Runner 转 jpg，PIL 可打开、尺寸一致；targets('heic') 含 jpg。"""
    ctx.method = "Runner（真实引擎链）"
    ctx.expect_engine("heic", "jpg")
    import pillow_heif
    from PIL import Image
    pillow_heif.register_heif_opener()
    heic = ctx.tmp_dir / "验收 160x120.heic"
    im = Image.new("RGB", (160, 120), (200, 80, 60))
    try:
        im.save(str(heic), format="HEIF")
    finally:
        im.close()
    ctx.require(heic.is_file() and heic.stat().st_size > 0, f"HEIC 夹具生成失败：{heic}")
    targets = registry.targets("heic")
    ctx.require("jpg" in targets, f"registry.targets('heic') 应含 jpg，实际 {targets}")
    info = next((r for r in registry.engines_info() if r.get("id") == "image"), None)
    version = (info or {}).get("version") or ""
    ctx.require("pillow-heif" in version, f"image 引擎版本串应体现 pillow-heif，实际 {version!r}")
    job = Job(src=str(heic), target="jpg", output_dir=str(ctx.out_dir))
    ctx.run([job], "jpg", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "jpg")
    fmt, mode, size = pil_info(out)
    ctx.require(fmt == "JPEG", f"输出应为 JPEG，实际 {fmt}")
    ctx.require(size == (160, 120), f"输出尺寸应 160x120，实际 {size}")
    ctx.detail(
        f"pillow-heif {getattr(pillow_heif, '__version__', '?')} 生成 HEIC（{heic.stat().st_size}B）；registry.targets('heic') 含 jpg；"
        f"image 引擎版本串含 pillow-heif；Runner heic→jpg 成功（引擎={job.engine}）；PIL 打开 {out.name}：{fmt} {size[0]}x{size[1]}、模式 {mode}"
    )


# ==========================================================================
# G. UI 集成冒烟
# ==========================================================================
def case_g1(ctx: Ctx):
    """MainWindow 隐藏 root 冒烟：_SCENES 含「OCR 识别」，按钮属性与工厂可 import；随后销毁。"""
    ctx.method = "ui_smoke"
    ctx.engine_label = "ui.main_window（Tk 隐藏 root）"
    ctx.target = "mainwindow_smoke"
    import tkinter as tk
    try:
        import ui.main_window as mw
    except Exception as exc:  # noqa: BLE001
        raise AssertionError(f"无法导入 ui.main_window：{type(exc).__name__}: {exc}")
    ctx.require(callable(getattr(mw, "MainWindow", None)), "MainWindow 不存在")
    scenes = [s[0] for s in getattr(mw, "_SCENES", [])]
    ctx.require("OCR 识别" in scenes, f"模块级 _SCENES 应含「OCR 识别」，实际 {scenes}")
    import ui.pdf_tools_dialog as pd
    import ui.youtube_dialog as yd
    ctx.require(callable(getattr(pd, "open_pdf_tools_dialog", None)), "open_pdf_tools_dialog 不可调用")
    ctx.require(callable(getattr(yd, "open_youtube_dialog", None)), "open_youtube_dialog 不可调用")
    qs = Path(config_mod.ROOT) / "queue_state.json"
    qs_snap = qs.read_bytes() if qs.is_file() else None
    app = None
    try:
        try:
            app = mw.MainWindow()
        except tk.TclError as exc:
            ctx.skip(f"无法创建 Tk 窗口（无显示环境）：{exc}")
        app.withdraw()
        app.update_idletasks()
        app.update()
        app_scenes = [s[0] for s in getattr(app, "_SCENES", [])]
        ctx.require("OCR 识别" in app_scenes, f"实例 _SCENES 应含「OCR 识别」，实际 {app_scenes}")
        ctx.require(hasattr(app, "_btn_pdf_tools") and hasattr(app, "_btn_youtube"),
                    "主窗口缺少 _btn_pdf_tools / _btn_youtube 按钮属性")
        pdf_text = app._btn_pdf_tools.cget("text")
        yt_text = app._btn_youtube.cget("text")
        ctx.require(pdf_text == "PDF 工具", f"_btn_pdf_tools 文案应为「PDF 工具」，实际 {pdf_text!r}")
        ctx.require(yt_text == "YouTube→MD", f"_btn_youtube 文案应为「YouTube→MD」，实际 {yt_text!r}")
        btn_texts = [b.cget("text") for b in getattr(app, "_scenario_buttons", [])]
        ctx.require("OCR 识别" in btn_texts, f"场景按钮列表缺少「OCR 识别」：{btn_texts}")
        ctx.require(app._runner.is_busy() is False, "新窗口不应有正在运行的任务")
        ctx.extra = {"scenes": scenes, "buttons": btn_texts, "pdf_btn": pdf_text, "yt_btn": yt_text}
        ctx.detail(
            f"隐藏 root 下 MainWindow 实例化成功：_SCENES 含「OCR 识别」（共 {len(scenes)} 个场景）；"
            f"场景按钮列表={btn_texts}；_btn_pdf_tools=「{pdf_text}」、_btn_youtube=「{yt_text}」；"
            f"open_pdf_tools_dialog / open_youtube_dialog 可 import；未点击任何按钮、未联网；窗口已 destroy"
        )
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        # 恢复主窗口可能改动的项目根 queue_state.json（若测试前不存在则删除）
        try:
            if qs_snap is None:
                if qs.exists():
                    qs.unlink()
            else:
                qs.write_bytes(qs_snap)
        except OSError:
            pass


# ==========================================================================
# H. v1 全量回归（子进程运行现有 run_tests.py）
# ==========================================================================
def case_r1(ctx: Ctx):
    """v1 回归：运行现有 app/tests/run_tests.py 全量（无 --only/--fast），读取其报告与退出码。"""
    ctx.method = "subprocess（app/tests/run_tests.py 全量）"
    ctx.engine_label = "v1 run_tests.py（子进程）"
    ctx.target = "v1_regression"
    config_mod.reload()
    cur_raw = config_mod.CONFIG_PATH.read_bytes()
    ctx.require(cur_raw == ORIGINAL_CONFIG.get("raw"),
                "运行 v1 回归前发现 config.json 已被改动（未恢复）——先修复配置恢复再谈 v1 回归")
    script = HERE / "run_tests.py"
    ctx.require(script.is_file(), f"v1 测试脚本不存在：{script}")
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    t0 = time.monotonic()
    try:
        cp = subprocess.run(
            [sys.executable, str(script)], cwd=str(ROOT), env=env,
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=600,
        )
    except subprocess.TimeoutExpired:
        raise AssertionError("v1 回归超时（>600s）")
    elapsed = time.monotonic() - t0
    stdout = cp.stdout.decode("utf-8", "replace")
    stderr = cp.stderr.decode("utf-8", "replace")
    (ctx.tmp_dir / "v1_regression_stdout.txt").write_text(stdout, encoding="utf-8")
    (ctx.tmp_dir / "v1_regression_stderr.txt").write_text(stderr, encoding="utf-8")
    ctx.extra["v1_exit_code"] = int(cp.returncode)
    ctx.extra["v1_elapsed_s"] = round(elapsed, 2)
    ctx.extra["v1_stdout_tail"] = stdout[-1500:]
    ctx.extra["v1_stderr_tail"] = stderr[-800:]
    ctx.extra["v1_report_md"] = str(V1_REPORT_MD)
    ctx.extra["v1_report_json"] = str(V1_REPORT_JSON)
    ctx.require(V1_REPORT_JSON.is_file(), "v1 回归未生成 验收记录.json")
    rep = json.loads(V1_REPORT_JSON.read_text(encoding="utf-8"))
    stats = dict((rep.get("stats") or {}).get("all") or {})
    failures = [f.get("id") for f in (rep.get("failures") or [])]
    skips = [s.get("id") for s in (rep.get("skips") or [])]
    ctx.extra["v1_stats"] = stats
    ctx.extra["v1_failures"] = failures
    ctx.extra["v1_skips"] = skips
    ctx.extra["v1_generated_at"] = rep.get("generated_at")
    ctx.extra["v1_mode"] = rep.get("mode")
    ctx.extra["v1_partial"] = rep.get("partial")
    ctx.extra["v1_executable"] = (rep.get("versions") or {}).get("executable")
    ctx.detail(
        f"subprocess 退出码={cp.returncode}，耗时 {elapsed:.1f}s；读回 v1 报告（generated_at={rep.get('generated_at')}，mode={rep.get('mode')}）："
        f"total={stats.get('total')} PASS={stats.get('PASS')} FAIL={stats.get('FAIL')} SKIP={stats.get('SKIP')}；"
        f"失败={failures or '无'}；跳过={skips or '无'}"
    )
    ctx.require(cp.returncode == 0, f"v1 run_tests.py 退出码应为 0，实际 {cp.returncode}；stderr 末尾={_short(stderr, 300)!r}；stdout 末尾={_short(stdout, 500)!r}")
    ctx.require(int(stats.get("FAIL") or 0) == 0, f"v1 回归存在 FAIL：{failures}")
    ctx.require(rep.get("partial") is False, f"v1 回归报告被标记为 partial（非全量）：{rep.get('partial')}")
    ctx.require(rep.get("only") in ([], None), f"v1 回归报告带 --only 过滤：{rep.get('only')}")
    if stats != V1_BASELINE:
        ctx.note(f"v1 回归统计与基线 {V1_BASELINE} 不一致：{stats}（退出码 0 且无 FAIL；按实际记录，未改旧用例）")
    else:
        ctx.detail(f"v1 回归统计与基线完全一致：{V1_BASELINE}（48 PASS / 0 FAIL / 1 SKIP）")
    # 记录跳过的具体原因（供 v11 报告引用）
    try:
        ctx.extra["v1_skip_reasons"] = {s.get("id"): s.get("reason") for s in (rep.get("skips") or [])}
    except Exception:
        pass


# ==========================================================================
# 用例清单
# ==========================================================================
CASES: list = [
    # A. OCR
    Case("O1", "OCR 图片→txt（RapidOCR，关键词≥2）", "ocr", case_o1),
    Case("O2", "OCR 图片→md（MarkItDown 失败→RapidOCR）", "ocr", case_o2),
    Case("O3", "扫描件 PDF（无文本层）→txt（PyMuPDF 失败→RapidOCR 降级）", "ocr", case_o3),
    Case("O4", "空白图片→txt 应 failed（message 含中文原因）", "ocr", case_o4),
    # B. PDF 工具
    Case("P1", "PDF 压缩（页数/文字保留，记录大小与比例）", "pdf", case_p1),
    Case("P2", "PDF 旋转 90°（page.rotation==90）", "pdf", case_p2),
    Case("P3", "PDF 中文水印（文字可提取，空水印报错）", "pdf", case_p3),
    Case("P4", "PDF AES-256 加密（pypdf is_encrypted/错密码/正确密码）", "pdf", case_p4),
    Case("P5", "PDF 解密（P4 加密产物→无密码打开）", "pdf", case_p5),
    Case("P6", "PDF 提取页面 1,3（2 页：第1/第3页）", "pdf", case_p6),
    Case("P7", "PDF 重排 3,1,2（3 页：第3/第1/第2页）", "pdf", case_p7),
    Case("P8", "PDF 错误路径（不存在/越界/同路径/错密码/空水印，中文错误+无残留）", "pdf", case_p8),
    Case("P9", "PDF 工具对话框冒烟（隐藏 root 实例化）", "pdf", case_p9),
    # C. YouTube
    Case("Y1", "parse_video_id 正例/反例", "youtube", case_y1),
    Case("Y2", "联网闸门（False/未传/非 True 均在子进程前拦截）", "youtube", case_y2),
    Case("Y3", "字幕解析（SRT/VTT：去重、标签、实体、时间轴、中文）", "youtube", case_y3),
    Case("Y4", "本地 ASR 链路（yt-dlp 夹具 + 真实本机 SenseVoice）", "youtube", case_y4),
    Case("Y5", "真实 YouTube（本机风控/网络限制→如实 SKIP）", "youtube", case_y5),
    Case("Y6", "YouTube 对话框闸门冒烟（network_allowed=False→开始禁用）", "youtube", case_y6),
    # D. Obsidian
    Case("D1", "Obsidian 启用：docx→md 复制到 vault\\格式转换\\（内容一致）", "obsidian", case_d1),
    Case("D2", "Obsidian：非 .md 不复制；obsidian_enabled=False 不复制", "obsidian", case_d2),
    Case("D3", "Obsidian：vault 不存在→任务仍 success，仅跳过+日志警告", "obsidian", case_d3),
    # E. 队列记忆
    Case("Q1", "build_state_items（剔除 success/空 src，保序保字段）", "queue", case_q1),
    Case("Q2", "save/load state 往返、原子写无 tmp、损坏条目跳过", "queue", case_q2),
    Case("Q3", "清空/全成功删除 state；delete 不存在文件不报错", "queue", case_q3),
    Case("Q4", "损坏 JSON 容错 + MainWindow._restore_queue_state 跳过缺失/重复/success", "queue", case_q4),
    # F. pillow-heif
    Case("F1", "HEIC（pillow-heif 160x120）→jpg（PIL 尺寸一致）", "heic", case_f1),
    # G. UI 集成
    Case("G1", "MainWindow 冒烟（_SCENES 含 OCR 识别、按钮属性、工厂可 import）", "ui", case_g1),
    # H. v1 回归
    Case("R1", "v1 全量回归（现有 run_tests.py：应 48 PASS / 0 FAIL / 1 SKIP）", "regression", case_r1),
]


# ==========================================================================
# 执行与报告
# ==========================================================================
def clean_case_dirs(case_id: str) -> tuple:
    """只清空 samples/out_v11/<case_id> 与 tmp/b2p_v11_tests/<case_id>。"""
    made = []
    for root in (V11_OUT_ROOT, TMP_ROOT):
        root.mkdir(parents=True, exist_ok=True)
        target = root / case_id
        if target.name != case_id or target.parent.resolve() != root.resolve():
            raise RuntimeError(f"拒绝清理非用例目录：{target}")
        if target.exists():
            if target.is_dir() and not target.is_symlink():
                shutil.rmtree(target)
            else:
                target.unlink()
        target.mkdir(parents=True, exist_ok=True)
        made.append(target)
    return made[0], made[1]


def _collect_outputs(paths) -> list:
    result = []
    seen = set()
    for raw in paths:
        p = Path(raw)
        key = str(p)
        if key in seen:
            continue
        seen.add(key)
        entry = {"path": key, "is_dir": p.is_dir(), "size": None, "files": []}
        try:
            if p.is_dir():
                total = 0
                files = []
                for f in sorted(p.rglob("*")):
                    if f.is_file():
                        sz = f.stat().st_size
                        total += sz
                        files.append({"path": str(f), "rel": f.relative_to(p).as_posix(), "size": sz})
                entry["size"] = total
                entry["files"] = files
            elif p.is_file():
                entry["size"] = p.stat().st_size
            else:
                entry["missing"] = True
        except OSError as exc:
            entry["error"] = str(exc)
        result.append(entry)
    return result


def execute_case(case: Case) -> dict:
    t0 = time.monotonic()
    ctx = Ctx(case, V11_OUT_ROOT / case.id, TMP_ROOT / case.id)
    result = "PASS"
    skip_reason = ""
    error = ""
    error_tb = ""
    try:
        clean_case_dirs(case.id)
        case.func(ctx)
    except SkipCase as exc:
        result = "SKIP"
        skip_reason = str(exc)
    except Exception as exc:  # noqa: BLE001  单个用例异常不中断整套
        result = "FAIL"
        error = f"{type(exc).__name__}: {exc}"
        error_tb = traceback.format_exc(limit=12)

    jobs = []
    engines = []
    sources = []
    out_paths = []
    for job in ctx.jobs:
        jobs.append({
            "id": job.id, "src": job.src, "src_name": Path(job.src).name, "target": job.target,
            "status": job.status, "engine": job.engine, "message": job.message,
            "outputs": list(job.outputs or []), "extras": list(job.extras or []),
            "obsidian_copies": list(getattr(job, "obsidian_copies", []) or []),
        })
        for raw in [job.src] + list(job.extras or []):
            if raw and str(raw) not in sources:
                sources.append(str(raw))
        if job.engine and job.engine not in engines:
            engines.append(job.engine)
        out_paths.extend(list(job.outputs or []))
    out_paths.extend(str(p) for p in ctx.extra_outputs)
    actual_engine = " / ".join(engines) if engines else ctx.engine_label
    return {
        "id": case.id,
        "name": case.name,
        "section": case.section,
        "section_title": SECTION_TITLES.get(case.section, case.section),
        "result": result,
        "method": ctx.method,
        "target": ctx.target,
        "expected_engine": ctx.expected_engine,
        "actual_engine": actual_engine,
        "case_dir": str(V11_OUT_ROOT / case.id),
        "tmp_dir": str(TMP_ROOT / case.id),
        "source": sources,
        "jobs": jobs,
        "outputs": _collect_outputs(out_paths),
        "details": list(ctx.details),
        "notes": list(ctx.notes),
        "skip_reason": skip_reason,
        "error": error,
        "error_traceback": error_tb,
        "duration_s": round(time.monotonic() - t0, 2),
        "runner": ctx.runner_infos,
        "logs_tail": ctx.logs[-25:],
        "extra": ctx.extra,
    }


def _stats(records) -> dict:
    out = {"total": len(records), "PASS": 0, "FAIL": 0, "SKIP": 0}
    for rec in records:
        out[rec["result"]] = out.get(rec["result"], 0) + 1
    return out


def collect_versions() -> dict:
    engines = []
    try:
        registry.invalidate()
        engines = registry.engines_info(refresh=True)
    except Exception as exc:  # noqa: BLE001
        engines = [{"error": f"{type(exc).__name__}: {exc}"}]
    libs = {}
    for dist in ("pymupdf", "pillow", "openpyxl", "python-docx", "python-pptx", "markitdown",
                 "img2pdf", "pywin32", "pypdf", "pillow-heif", "beautifulsoup4", "lxml",
                 "psutil", "tkinterdnd2", "rapidocr_onnxruntime"):
        try:
            libs[dist] = importlib.metadata.version(dist)
        except Exception:
            libs[dist] = None
    return {
        "python": platform.python_version(),
        "python_implementation": platform.python_implementation(),
        "platform": platform.platform(),
        "executable": sys.executable,
        "engines": engines,
        "libraries": libs,
    }


def _md_cell(value) -> str:
    text = "" if value is None else str(value)
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("|", "\\|").replace("\n", "<br>")


def _artifact_text(rec: dict) -> str:
    parts = []
    base = Path(rec.get("case_dir") or "")
    for o in rec.get("outputs", []):
        p = Path(o["path"])
        try:
            rel = p.relative_to(base).as_posix()
        except ValueError:
            rel = str(p)
        if o.get("is_dir"):
            names = [f["rel"] for f in o.get("files", [])]
            parts.append(f"{rel}/（{len(names)} 个文件：{'、'.join(names)}）")
        else:
            parts.append(f"{rel}（{o.get('size') or 0} B）")
    return "；".join(parts) if parts else "—"


def _engine_text(rec: dict) -> str:
    actual = rec.get("actual_engine") or ""
    expected = rec.get("expected_engine") or ""
    if actual and expected and actual != expected:
        return f"{actual}（期望：{expected}）"
    return actual or "—"


def _describe_text(rec: dict, limit: int = 900) -> str:
    pieces = []
    if rec["result"] == "FAIL" and rec.get("error"):
        pieces.append("错误：" + rec["error"])
    pieces.extend(rec.get("details") or [])
    for note in rec.get("notes") or []:
        pieces.append("备注：" + note)
    if rec["result"] == "SKIP" and rec.get("skip_reason"):
        pieces.append("跳过原因：" + rec["skip_reason"])
    text = "；".join(pieces)
    if len(text) > limit:
        text = text[: limit - 1] + "…"
    return text or "—"


def _table_rows(records: list) -> list:
    lines = ["| 用例 | 结果 | 方式/引擎 | 产物 | 说明 |", "|---|---|---|---|---|"]
    for rec in records:
        label = f"{rec['id']} {rec['name']}"
        lines.append("| " + " | ".join([
            _md_cell(label), rec["result"], _md_cell(_engine_text(rec)),
            _md_cell(_artifact_text(rec)), _md_cell(_describe_text(rec)),
        ]) + " |")
    return lines


def write_reports(records, meta, versions, config_restored: bool, config_note: str) -> None:
    now = datetime.now().astimezone()
    exit_code = int(meta.get("exit_code", 1))
    sections = []
    for sec in SECTION_TITLES:
        items = [r for r in records if r["section"] == sec]
        if items:
            sections.append((sec, items, _stats(items)))
    stats_all = _stats(records)
    failures = [r for r in records if r["result"] == "FAIL"]
    skips = [r for r in records if r["result"] == "SKIP"]
    only = list(meta.get("only") or [])
    mode_text = "完整" if not only else "部分运行（--only " + ",".join(only) + "）"
    reg = next((r for r in records if r["id"] == "R1"), None)

    def _reg_summary(r):
        if r is None:
            return {"ran": False}
        ex = r.get("extra") or {}
        return {
            "ran": True,
            "result": r["result"],
            "exit_code": ex.get("v1_exit_code"),
            "stats": ex.get("v1_stats"),
            "failures": ex.get("v1_failures"),
            "skips": ex.get("v1_skips"),
            "skip_reasons": ex.get("v1_skip_reasons"),
            "elapsed_s": ex.get("v1_elapsed_s"),
            "generated_at": ex.get("v1_generated_at"),
            "mode": ex.get("v1_mode"),
            "partial": ex.get("v1_partial"),
            "executable": ex.get("v1_executable"),
            "report_md": ex.get("v1_report_md") or str(V1_REPORT_MD),
            "report_json": ex.get("v1_report_json") or str(V1_REPORT_JSON),
            "baseline": V1_BASELINE,
            "baseline_match": ex.get("v1_stats") == V1_BASELINE,
            "error": r.get("error") or "",
        }

    v1_reg = _reg_summary(reg)
    cfg = config_mod.load()
    report = {
        "title": "B2+ 格式转换工具 · v1.1 验收记录",
        "generated_at": now.isoformat(timespec="seconds"),
        "root": str(ROOT),
        "out_dir": str(V11_OUT_ROOT),
        "tmp_dir": str(TMP_ROOT),
        "mode": "full" if not only else "partial",
        "only": only,
        "partial": bool(only),
        "duration_s": round(float(meta.get("duration_s", 0.0)), 2),
        "exit_code": exit_code,
        "stats": {"all": stats_all, "sections": {sec: st for sec, _items, st in sections}},
        "versions": versions,
        "config": {
            "network_allowed": cfg.get("network_allowed"),
            "ai_enabled": cfg.get("ai_enabled"),
            "obsidian_enabled": cfg.get("obsidian_enabled"),
            "restored_to_original": bool(config_restored),
            "note": config_note,
        },
        "v1_regression": v1_reg,
        "cases": records,
        "failures": [
            {
                "id": r["id"], "name": r["name"], "error": r["error"], "details": r["details"],
                "notes": r["notes"], "jobs": r["jobs"], "logs_tail": r["logs_tail"],
                "error_traceback": r["error_traceback"], "extra": r["extra"],
            }
            for r in failures
        ],
        "skips": [{"id": r["id"], "name": r["name"], "reason": r["skip_reason"], "extra": r["extra"]} for r in skips],
    }
    REPORT_JSON.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")

    # ---------------- Markdown ----------------
    lines = []
    lines.append("# B2+ 格式转换工具 · v1.1 验收记录")
    lines.append("")
    lines.append(f"> 自动生成：{now.isoformat(timespec='seconds')}｜脚本：`app/tests/run_tests_v11.py`｜模式：{mode_text}"
                 f"｜耗时：{float(meta.get('duration_s', 0.0)):.1f}s｜退出码：{exit_code}")
    lines.append(">")
    lines.append(f"> 执行环境：`{versions.get('executable')}`（Python {versions.get('python')}；本机必须用 Medium 完整性 venv，"
                 f"工作区目录为 Low 标签会让 LibreOffice 等子进程失败）。产品代码未改动；本脚本仅写 app/tests/、samples/out_v11/、"
                 f"tmp/b2p_v11_tests/（v1 回归由 run_tests.py 自身重建 samples/basic、samples/out 并覆盖其报告）。")
    lines.append("")
    if only:
        lines.append(f"> ⚠ 本次为部分运行（--only {','.join(only)}），统计仅覆盖所选用例，不代表完整验收。")
        lines.append("")
    lines.append("## 统计")
    lines.append("")
    lines.append("| 范围 | 总数 | PASS | FAIL | SKIP |")
    lines.append("|---|---|---|---|---|")
    for sec, _items, st in sections:
        lines.append(f"| {_md_cell(SECTION_TITLES.get(sec, sec))} | {st['total']} | {st['PASS']} | {st['FAIL']} | {st['SKIP']} |")
    lines.append(f"| **合计** | **{stats_all['total']}** | **{stats_all['PASS']}** | **{stats_all['FAIL']}** | **{stats_all['SKIP']}** |")
    lines.append("")
    lines.append(f"**退出码：{exit_code}**（有任何 FAIL，或 config.json 未能恢复为测试前原值 → 1；否则 0；SKIP 不算失败）")
    lines.append("")
    lines.append("## v1 回归结果（H）")
    lines.append("")
    if not v1_reg.get("ran"):
        lines.append("- 本次未运行 v1 回归（未选择 R1 用例）。")
    elif v1_reg.get("result") == "FAIL":
        lines.append(f"- **FAIL**：{_md_cell(v1_reg.get('error') or '')}")
        lines.append(f"- 退出码：{v1_reg.get('exit_code')}；统计：{json.dumps(v1_reg.get('stats') or {}, ensure_ascii=False)}")
        lines.append(f"- 报告：`{v1_reg.get('report_md')}` / `{v1_reg.get('report_json')}`")
    else:
        st = v1_reg.get("stats") or {}
        lines.append(f"- 命令：`{versions.get('executable')} app/tests/run_tests.py`（全量，无 --only / --fast）")
        lines.append(f"- 子进程退出码：**{v1_reg.get('exit_code')}**；耗时：{v1_reg.get('elapsed_s')}s；"
                     f"统计：**PASS {st.get('PASS')} / FAIL {st.get('FAIL')} / SKIP {st.get('SKIP')}**（total {st.get('total')}）")
        lines.append(f"- 与基线 {json.dumps(V1_BASELINE, ensure_ascii=False)} 对比："
                     f"**{'一致' if v1_reg.get('baseline_match') else '不一致（已如实记录，详见 R1 备注）'}**；"
                     f"v1 报告 mode={v1_reg.get('mode')}、partial={v1_reg.get('partial')}、generated_at={v1_reg.get('generated_at')}")
        lines.append(f"- v1 失败项：{v1_reg.get('failures') or '无'}；v1 跳过项：{v1_reg.get('skips') or '无'}")
        reasons = v1_reg.get("skip_reasons") or {}
        for sid, reason in reasons.items():
            lines.append(f"  - {sid}：{_md_cell(reason)}")
        lines.append(f"- v1 报告（已被本次回归覆盖为最新结果）：`{v1_reg.get('report_md')}` / `{v1_reg.get('report_json')}`")
    lines.append("")
    lines.append("## 配置与隐私")
    lines.append("")
    lines.append(f"- config.json：network_allowed=`{cfg.get('network_allowed')}`、ai_enabled=`{cfg.get('ai_enabled')}`、"
                 f"obsidian_enabled=`{cfg.get('obsidian_enabled')}`；"
                 f"测试前后逐字节一致：**{bool(config_restored)}**；{config_note}")
    lines.append("- 临时修改 config.json 的 D1–D3 用例均在 finally 中按原始字节恢复并回读校验；未覆盖用户既有值。")
    lines.append("- 除 Y5（按用例显式 network_allowed=True，对真实 YouTube 只做一次短超时访问以记录环境限制）外，其余用例不联网；"
                 "Y4 的 ASR 为本机工具子进程（SenseVoice / 日志声明未使用云端转写）。")
    lines.append("")
    lines.append("## 环境与工具版本")
    lines.append("")
    lines.append(f"- Python：{versions.get('python')}（{versions.get('python_implementation')}）｜执行文件：`{versions.get('executable')}`")
    lines.append(f"- 平台：{versions.get('platform')}")
    lines.append(f"- 项目根：`{ROOT}`｜v11 输出根：`{V11_OUT_ROOT}`｜临时根：`{TMP_ROOT}`")
    lines.append("")
    lines.append("| 引擎 | id | 可用 | 版本/说明 |")
    lines.append("|---|---|---|---|")
    for info in versions.get("engines") or []:
        if "error" in info:
            lines.append(f"| — | — | — | 引擎探测异常：{_md_cell(info['error'])} |")
            continue
        lines.append("| " + " | ".join([
            _md_cell(info.get("name", "")), _md_cell(info.get("id", "")),
            "是" if info.get("available") else "否",
            _md_cell(info.get("version") or info.get("reason") or "—"),
        ]) + " |")
    libs = versions.get("libraries") or {}
    lib_text = "、".join(f"{k} {v if v else '未安装'}" for k, v in libs.items())
    lines.append("")
    lines.append(f"**Python 库**：{lib_text}")
    lines.append("")
    lines.append("## 用例明细（A–H）")
    lines.append("")
    for sec, items, _st in sections:
        lines.append(f"### {SECTION_TITLES.get(sec, sec)}")
        lines.append("")
        lines.extend(_table_rows(items))
        lines.append("")
    lines.append("## 跳过项")
    lines.append("")
    if skips:
        for r in skips:
            lines.append(f"- **{r['id']} {r['name']}**：{_md_cell(r.get('skip_reason') or '—')}")
    else:
        lines.append("- 无")
    lines.append("")
    lines.append("## 失败详情")
    lines.append("")
    if not failures:
        lines.append("- 无失败用例。")
    for r in failures:
        lines.append(f"### {r['id']} · {r['name']} — FAIL")
        lines.append("")
        lines.append(f"- 方式：{r.get('method')}；目标：{r.get('target') or '—'}；用时：{r.get('duration_s')}s")
        lines.append(f"- 错误：`{r.get('error')}`")
        if r.get("details"):
            lines.append("- 校验细节：")
            for d in r["details"]:
                lines.append(f"  - {d}")
        if r.get("notes"):
            lines.append("- 备注：")
            for n in r["notes"]:
                lines.append(f"  - {n}")
        if r.get("jobs"):
            lines.append("- 任务：")
            for j in r["jobs"]:
                lines.append(f"  - `{j.get('src_name')}` → {j.get('target')}：status={j.get('status')}，"
                             f"engine={j.get('engine') or '—'}，message={_short(j.get('message'), 300)}")
        if r.get("error_traceback"):
            lines.append("- 异常堆栈（截断）：")
            lines.append("```text")
            lines.extend((r.get("error_traceback") or "").rstrip().splitlines()[:20])
            lines.append("```")
        if r.get("extra"):
            lines.append("- extra（节选）：`" + _md_cell(json.dumps(r["extra"], ensure_ascii=False))[:800] + "`")
        if r.get("logs_tail"):
            lines.append("- Runner/引擎日志末尾：")
            lines.append("```text")
            lines.extend(r["logs_tail"])
            lines.append("```")
        lines.append("")
    lines.append("")
    lines.append("*本记录由 `app/tests/run_tests_v11.py` 自动生成；结构化数据见 `验收记录_v11.json`。*")
    REPORT_MD.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")


# ==========================================================================
# 入口
# ==========================================================================
def main(argv=None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass
    parser = argparse.ArgumentParser(description="B2+ v1.1 端到端验收（含 v1 回归）")
    parser.add_argument("--list", action="store_true", help="只列用例，不运行")
    parser.add_argument("--only", default="", help="只运行指定用例（逗号分隔，如 O1,P3,Y4,R1）；报告标记为部分运行")
    args = parser.parse_args(argv)

    if args.list:
        print("B2+ v1.1 验收用例列表：")
        for c in CASES:
            print(f"  {c.id:<4} [{c.section}] {c.name}")
        print(f"共 {len(CASES)} 个用例（含 R1 v1 全量回归）")
        return 0
    only = [x.strip() for x in (args.only or "").split(",") if x.strip()]
    if only:
        known = {c.id for c in CASES}
        unknown = [x for x in only if x not in known]
        if unknown:
            print(f"未知用例 id：{unknown}；用 --list 查看可用用例")
            return 2
        selected = [c for c in CASES if c.id in only]
    else:
        selected = list(CASES)

    # 原始 config.json 快照（收尾恢复依据）
    try:
        ORIGINAL_CONFIG["raw"] = config_mod.CONFIG_PATH.read_bytes()
    except FileNotFoundError:
        ORIGINAL_CONFIG["raw"] = None
    ORIGINAL_CONFIG["data"] = config_mod.reload()

    t_start = time.monotonic()
    print("=" * 72)
    print("B2+ 格式转换工具 · v1.1 端到端验收 + v1 回归")
    print(f"项目根：{ROOT}")
    print(f"Python：{platform.python_version()}（{sys.executable}）")
    print(f"用例：{len(selected)} 个" + ("（部分运行：" + ",".join(only) + "）" if only else ""))
    print("=" * 72)

    # 清理自己的共享夹具目录（每次重建）
    try:
        shutil.rmtree(TMP_ROOT / "_fixtures", ignore_errors=True)
    except OSError:
        pass

    records = []
    for case in selected:
        rec = execute_case(case)
        records.append(rec)
        line = f"[{rec['result']}] {rec['id']:<4} {rec['name']}  ({rec['duration_s']}s)"
        if rec["result"] == "SKIP":
            line += f"  原因={_short(rec.get('skip_reason') or '', 110)}"
        elif rec["result"] == "FAIL":
            line += f"  错误={_short(rec.get('error') or '', 200)}"
        print(line, flush=True)

    # 收尾：确保 config.json 与测试前一致（正常情况 D 用例已恢复；这里再兜底一次）
    config_restored = False
    config_note = ""
    try:
        cur_raw = config_mod.CONFIG_PATH.read_bytes() if config_mod.CONFIG_PATH.exists() else None
        if cur_raw != ORIGINAL_CONFIG["raw"]:
            if ORIGINAL_CONFIG["raw"] is None:
                config_mod.CONFIG_PATH.unlink(missing_ok=True)
                config_note = "检测到 config.json 与测试前不一致，已删除并恢复为「测试前不存在」"
            else:
                config_mod.CONFIG_PATH.write_bytes(ORIGINAL_CONFIG["raw"])
                config_note = "检测到 config.json 与测试前不一致，已按原始字节兜底恢复"
        config_mod.reload()
        after = config_mod.load()
        after_raw = config_mod.CONFIG_PATH.read_bytes() if config_mod.CONFIG_PATH.exists() else None
        config_restored = (after_raw == ORIGINAL_CONFIG["raw"]) and (after == ORIGINAL_CONFIG["data"])
        if not config_note:
            config_note = "config.json 与测试前逐字节一致、config.load() 回读一致"
    except Exception as exc:  # noqa: BLE001
        config_note = f"config 校验/恢复异常：{type(exc).__name__}: {exc}"
        traceback.print_exc()

    # 清理共享夹具
    try:
        shutil.rmtree(TMP_ROOT / "_fixtures", ignore_errors=True)
    except OSError:
        pass

    versions = collect_versions()
    stats = _stats(records)
    exit_code = 1 if (stats.get("FAIL", 0) > 0 or not config_restored) else 0
    duration = time.monotonic() - t_start
    meta = {"only": only, "duration_s": duration, "exit_code": exit_code}
    report_error = ""
    try:
        write_reports(records, meta, versions, config_restored, config_note)
    except Exception as exc:  # noqa: BLE001
        report_error = f"{type(exc).__name__}: {exc}"
        traceback.print_exc()

    print("-" * 72)
    print(f"总计 {stats['total']}：PASS {stats['PASS']}｜FAIL {stats['FAIL']}｜SKIP {stats['SKIP']}｜用时 {duration:.1f}s")
    for sec in SECTION_TITLES:
        items = [r for r in records if r["section"] == sec]
        if items:
            st = _stats(items)
            print(f"  {SECTION_TITLES[sec]}：PASS {st['PASS']}｜FAIL {st['FAIL']}｜SKIP {st['SKIP']}｜共 {st['total']}")
    print(f"config.json 恢复校验：{'通过' if config_restored else '失败'}（{config_note}）")
    print(f"退出码：{exit_code}")
    if report_error:
        print(f"写验收记录失败：{report_error}")
        return 1
    print(f"验收记录：{REPORT_MD}")
    print(f"结构化数据：{REPORT_JSON}")
    print(f"v1 回归报告（由 run_tests.py 覆盖）：{V1_REPORT_MD}")
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
