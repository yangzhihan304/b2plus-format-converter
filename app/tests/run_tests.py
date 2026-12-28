#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""B2+ 单窗口格式转换工具 · 端到端验收测试。

用法（项目 venv）：
    .venv\\Scripts\\python.exe app\\tests\\run_tests.py
    .venv\\Scripts\\python.exe app\\tests\\run_tests.py --fast          # 跳过重型项
    .venv\\Scripts\\python.exe app\\tests\\run_tests.py --list          # 只列用例，不生成样本
    .venv\\Scripts\\python.exe app\\tests\\run_tests.py --only C01,B3   # 只跑指定用例（报告标记为部分运行）

流程：
1) 调用 make_samples.build_all() 重建 samples\\basic；
2) 每个用例运行前只清空并重建 samples\\out\\<case_id>\\；
3) 用 ConversionRunner 走与 GUI 相同的真实转换流程（C02 按用例要求直调 libreoffice 引擎）；
4) 用第三方库（PyMuPDF / Pillow / openpyxl / python-docx / zipfile / ffprobe ...）重新打开产物校验；
5) 写 app\\tests\\验收记录.md 与 app\\tests\\验收记录.json。

退出码：有任何 FAIL → 1；否则 0（SKIP、--fast 跳过都不算失败）。
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import importlib.metadata
import json
import platform
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable

HERE = Path(__file__).resolve().parent
APP_DIR = HERE.parent
ROOT = APP_DIR.parent
for _p in (str(APP_DIR), str(HERE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from core import config as config_mod  # noqa: E402
from core import job as job_mod  # noqa: E402
from core import registry  # noqa: E402
from core.job import Job  # noqa: E402
from core.runner import ConversionRunner  # noqa: E402
from engines.base import JobContext  # noqa: E402
import make_samples  # noqa: E402

SAMPLES_DIR = ROOT / "samples"
BASIC_DIR = SAMPLES_DIR / "basic"
OUT_ROOT = SAMPLES_DIR / "out"
REPORT_MD = HERE / "验收记录.md"
REPORT_JSON = HERE / "验收记录.json"

# 普通用例的 Runner join 上限（秒）。Office COM 相关用例单独给到 150s：
# 产品侧 office_com 默认 com_timeout_seconds=90s，超时后应自动回退 LibreOffice。
# 任何用例超过上限都会取消并记 FAIL，随后继续下一个用例，避免整套卡死。
DEFAULT_TIMEOUT = 120.0


# ==========================================================================
# 校验工具（全部用真实库重新打开产物）
# ==========================================================================
class SkipCase(Exception):
    """用例跳过（缺样本 / 依赖缺失 / --fast）。"""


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


def _short(text, limit: int = 160) -> str:
    value = " ".join(str(text or "").split())
    return value if len(value) <= limit else value[: max(0, limit - 1)] + "…"


def _has_cjk(text: str) -> bool:
    return bool(re.search(r"[\u4e00-\u9fff]", text or ""))


def _first_kw(text: str, keywords) -> str:
    for kw in keywords:
        if kw in text:
            return kw
    return ""


def pil_info(path) -> tuple:
    """PIL 完整解码产物，返回 (format, mode, size)。"""
    Image = _pil_image()
    with Image.open(str(path)) as im:
        im.load()
        fmt = im.format or ""
        mode = im.mode
        size = im.size
    return fmt, mode, size


def pdf_pages_text(path) -> tuple:
    """PyMuPDF 打开 PDF，返回 (页数, [每页文本])。"""
    fitz = _fitz()
    doc = fitz.open(str(path))
    try:
        count = int(doc.page_count)
        texts = []
        for i in range(count):
            texts.append(doc[i].get_text("text") or "")
        return count, texts
    finally:
        doc.close()


def pdf_page_rects(path) -> list:
    fitz = _fitz()
    doc = fitz.open(str(path))
    try:
        return [(round(float(doc[i].rect.width), 2), round(float(doc[i].rect.height), 2))
                for i in range(int(doc.page_count))]
    finally:
        doc.close()


def read_csv_rows(path, delimiter: str = ",") -> list:
    with open(str(path), "r", encoding="utf-8-sig", newline="") as fh:
        return [row for row in csv.reader(fh, delimiter=delimiter)]


def ffprobe_info(path) -> dict:
    exe = shutil.which("ffprobe") or "ffprobe"
    cmd = [
        exe, "-v", "error",
        "-show_entries", "format=duration,format_name:stream=index,codec_type,codec_name,duration",
        "-of", "json", str(path),
    ]
    try:
        cp = subprocess.run(cmd, capture_output=True, timeout=90)
    except FileNotFoundError:
        raise AssertionError("未找到 ffprobe（PATH 中不存在），无法校验音视频产物")
    if cp.returncode != 0:
        raise AssertionError(
            f"ffprobe 读取失败（rc={cp.returncode}）：{cp.stderr.decode('utf-8', 'replace').strip()[:200]}"
        )
    try:
        return json.loads(cp.stdout.decode("utf-8", "replace"))
    except Exception as exc:
        raise AssertionError(f"ffprobe 输出无法解析：{exc}")


def _duration(info: dict):
    try:
        return float((info.get("format") or {}).get("duration"))
    except (TypeError, ValueError):
        pass
    for stream in info.get("streams") or []:
        try:
            return float(stream.get("duration"))
        except (TypeError, ValueError):
            continue
    return None


# ==========================================================================
# 用例执行上下文
# ==========================================================================
@dataclass
class Case:
    id: str
    name: str
    section: str          # engine / boundary
    func: Callable
    heavy: bool = False   # --fast 跳过


class CaseContext:
    def __init__(self, case: Case, out_dir: Path, samples: dict):
        self.case = case
        self.id = case.id
        self.name = case.name
        self.section = case.section
        self.out_dir = Path(out_dir)
        self.samples = samples
        self.details: list = []
        self.notes: list = []
        self.jobs: list = []
        self.runner_infos: list = []
        self.logs: list = []
        self.expected_engine = ""
        self.target = ""
        self.method = "runner"
        self.extra: dict = {}

    # ---- 记录 ----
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

    def expect(self, src_ext: str, target: str, override: str = None) -> str:
        """记录目标与期望引擎（engines_for 第一个 name；override 用于强制直调用例）。"""
        self.target = target
        if override is not None:
            self.expected_engine = override
            return override
        try:
            chain = registry.engines_for(src_ext, target)
            self.expected_engine = (chain[0].name or chain[0].id) if chain else ""
        except Exception as exc:  # noqa: BLE001
            self.expected_engine = ""
            self.note(f"读取期望引擎失败：{exc}")
        return self.expected_engine

    def sample(self, key: str, label: str = "") -> Path:
        raw = self.samples.get(key)
        if not raw:
            self.skip(f"缺少样本 {label or key}（samples/basic 中不存在）")
        path = Path(raw)
        if not path.is_file():
            self.skip(f"缺少样本 {path.name}（samples/basic 中不存在）")
        return path

    # ---- Runner ----
    def outputs(self, job: Job) -> list:
        return [Path(p) for p in (job.outputs or [])]

    def succeed(self, job: Job, label: str = "") -> list:
        self.require(
            job.status == job_mod.SUCCESS,
            f"{label}期望 status=success，实际 {job.status}：{_short(job.message, 500)}",
        )
        self.require(bool(job.outputs), f"{label}job.outputs 为空")
        return list(job.outputs)

    def one_output(self, job: Job, suffix: str, label: str = "") -> Path:
        outs = self.outputs(job)
        self.require(len(outs) == 1, f"{label}期望 1 个输出，实际 {len(outs)} 个：{[p.name for p in outs]}")
        path = outs[0]
        self.require(path.is_file(), f"{label}输出不是文件：{path}")
        self.require(path.stat().st_size > 0, f"{label}输出为空文件：{path.name}")
        self.require(
            path.suffix.lower() == "." + str(suffix).lower().lstrip("."),
            f"{label}输出扩展名应为 .{suffix}，实际 {path.name}",
        )
        return path

    def run(self, jobs, target: str, merge: bool = False, timeout: float = DEFAULT_TIMEOUT, tag: str = ""):
        """走 ConversionRunner 真实流程并等待结束；超时则取消并判定失败。"""
        if isinstance(jobs, Job):
            jobs = [jobs]
        jobs = list(jobs)
        for job in jobs:
            if not job.target:
                job.target = target
            # 注意：不能把空 output_dir 填成用例目录——空字符串的语义是「输出到源文件所在目录」
            # （见 core/runner.py），B9 专门验证该行为。
        runner = ConversionRunner(log_fn=lambda level, msg: self.logs.append(f"{level} {msg}"))
        if not runner.start(jobs, target, merge=merge):
            raise AssertionError("ConversionRunner.start 返回 False（runner 忙）")
        t0 = time.monotonic()
        runner.join(timeout)
        elapsed = time.monotonic() - t0
        info = {
            "tag": tag,
            "target": target,
            "merge": bool(merge),
            "timeout_s": timeout,
            "elapsed_s": round(elapsed, 3),
            "finished": bool(runner.finished),
            "running": bool(runner.running),
            "is_busy": bool(runner.is_busy()),
            "cancelled": bool(runner.cancelled),
            "total": runner.total,
            "index": runner.index,
            "overall": round(float(runner.overall or 0.0), 4),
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
# 1) 文档 / Office：C01 – C06, C12 – C15
# ==========================================================================
def c01(ctx: CaseContext):
    ctx.expect("docx", "pdf")
    src = ctx.sample("docx", "测试 文档.docx")
    job = Job(src=str(src), target="pdf", output_dir=str(ctx.out_dir))
    ctx.run([job], "pdf", timeout=150)
    ctx.succeed(job)
    pdf = ctx.one_output(job, "pdf")
    pages, texts = pdf_pages_text(pdf)
    ctx.require(pages >= 1, f"fitz 页数应 ≥1，实际 {pages}")
    full = "\n".join(texts)
    kw = _first_kw(full, ("测试", "格式转换"))
    ctx.require(bool(kw), f"PDF 文本未包含「测试」或「格式转换」；前 120 字：{full[:120]!r}")
    ctx.detail(f"fitz 页数={pages}；文本含「{kw}」；大小={pdf.stat().st_size}B")
    if ctx.expected_engine and job.engine != ctx.expected_engine:
        ctx.note(f"首选引擎 {ctx.expected_engine} 未完成，实际由备用引擎 {job.engine} 完成（自动回退）")


def c02(ctx: CaseContext):
    """仅 LibreOffice：绕过注册表链，直接取 id=libreoffice 的实例调 convert。"""
    ctx.expect("docx", "pdf", override="LibreOffice")
    ctx.method = "direct_engine"
    src = ctx.sample("docx", "测试 文档.docx")
    eng = next((e for e in registry.all_engines() if e.id == "libreoffice"), None)
    ctx.require(eng is not None, "注册表中找不到 id=libreoffice 的引擎")
    ok, reason, _version = registry.availability(eng, refresh=True)
    ctx.require(ok, f"LibreOffice 不可用：{reason}")
    ctx.require(bool(eng.supports("docx", "pdf")), "LibreOffice 能力表不含 docx→pdf")

    job = Job(src=str(src), target="pdf", output_dir=str(ctx.out_dir))
    ctx.jobs.append(job)
    scratch = ROOT / "tmp" / f"direct_libreoffice_{job.id}"
    cancel = threading.Event()
    job.engine = eng.name or eng.id
    job.status = job_mod.RUNNING
    try:
        ctx_obj = JobContext(
            job, scratch, cancel,
            log=lambda m, _n=job.engine: ctx.logs.append(f"INFO [direct][{_n}] {m}"),
            progress=lambda v: None,
            config={**config_mod.load(), "timeout_seconds": 120},
        )
        try:
            produced = eng.convert(job, ctx_obj) or []
            if not produced:
                raise AssertionError("LibreOffice 引擎未返回任何产物")
            final_paths = []
            for raw in produced:
                p = Path(raw)
                ctx.require(p.exists(), f"引擎声明的产物不存在：{p}")
                ctx.require(p.is_file() and p.stat().st_size > 0, f"引擎产物为空：{p.name}")
                # _install_output 是实例方法（非 staticmethod）；这里用一次性实例调用，行为与 Runner 落盘一致
                final_paths.append(ConversionRunner()._install_output(p, ctx.out_dir))
            job.outputs = [str(p) for p in final_paths]
            job.status = job_mod.SUCCESS
            job.message = "；".join(str(p) for p in final_paths)
        except Exception as exc:
            job.status = job_mod.FAILED
            job.message = str(exc)
            raise
    finally:
        shutil.rmtree(scratch, ignore_errors=True)

    ctx.succeed(job)
    pdf = ctx.one_output(job, "pdf")
    pages, texts = pdf_pages_text(pdf)
    ctx.require(pages >= 1, f"fitz 页数应 ≥1，实际 {pages}")
    full = "\n".join(texts)
    kw = _first_kw(full, ("测试", "格式转换"))
    ctx.require(bool(kw), f"PDF 文本未包含「测试」或「格式转换」；前 120 字：{full[:120]!r}")
    ctx.detail(f"直调 id=libreoffice（绕过 office_com 链）；fitz 页数={pages}；文本含「{kw}」；大小={pdf.stat().st_size}B")


def c03(ctx: CaseContext):
    ctx.expect("xlsx", "pdf")
    src = ctx.sample("xlsx", "表格.xlsx")
    job = Job(src=str(src), target="pdf", output_dir=str(ctx.out_dir))
    ctx.run([job], "pdf", timeout=150)
    ctx.succeed(job)
    pdf = ctx.one_output(job, "pdf")
    pages, texts = pdf_pages_text(pdf)
    ctx.require(pages >= 1, f"fitz 页数应 ≥1，实际 {pages}")
    full = "\n".join(texts)
    kw = _first_kw(full, ("张三", "12"))
    ctx.require(bool(kw), f"PDF 文本未包含「张三」或「12」；前 120 字：{full[:120]!r}")
    ctx.detail(f"fitz 页数={pages}；文本含「{kw}」；大小={pdf.stat().st_size}B")
    if ctx.expected_engine and job.engine != ctx.expected_engine:
        ctx.note(f"首选引擎 {ctx.expected_engine} 未完成，实际由备用引擎 {job.engine} 完成（自动回退）")


def c04a(ctx: CaseContext):
    ctx.expect("xlsx", "csv")
    src = ctx.sample("xlsx", "表格.xlsx")
    job = Job(src=str(src), target="csv", output_dir=str(ctx.out_dir))
    ctx.run([job], "csv", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "csv")
    rows = read_csv_rows(out)
    cells = [str(c) for row in rows for c in row]
    missing = [v for v in ("张三", "李四", "12", "34") if v not in cells]
    ctx.require(not missing, f"csv（utf-8-sig）缺少值 {missing}；实际 rows={rows}")
    ctx.require(any("姓名" in c for c in cells) and any("数值" in c for c in cells),
                f"csv 缺少表头 姓名/数值；实际 rows={rows}")
    ctx.detail(f"csv.reader 读 utf-8-sig：行数={len(rows)}；表头={rows[0] if rows else []}；张三/李四/12/34 齐全")


def c04b(ctx: CaseContext):
    ctx.expect("csv", "xlsx")
    src = ctx.sample("csv", "数据.csv")
    job = Job(src=str(src), target="xlsx", output_dir=str(ctx.out_dir))
    ctx.run([job], "xlsx", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "xlsx")
    from openpyxl import load_workbook
    wb = load_workbook(str(out), read_only=True, data_only=True)
    try:
        rows = [["" if v is None else str(v) for v in row] for row in wb.active.iter_rows(values_only=True)]
        sheetnames = list(wb.sheetnames)
    finally:
        wb.close()
    cells = [c for row in rows for c in row]
    missing = [v for v in ("张三", "李四", "12", "34") if v not in cells]
    ctx.require(not missing, f"xlsx 缺少值 {missing}；实际 rows={rows}")
    ctx.require(len([r for r in rows if any(str(c).strip() for c in r)]) >= 3, f"xlsx 数据行不足：{rows}")
    ctx.detail(f"openpyxl 读回：sheets={sheetnames}，行数={len(rows)}；张三/李四/12/34 齐全（含城市列数据）")


def c05(ctx: CaseContext):
    ctx.expect("pptx", "pdf")
    src = ctx.sample("pptx", "演示.pptx")
    job = Job(src=str(src), target="pdf", output_dir=str(ctx.out_dir))
    ctx.run([job], "pdf", timeout=150)
    ctx.succeed(job)
    pdf = ctx.one_output(job, "pdf")
    pages, texts = pdf_pages_text(pdf)
    ctx.require(pages >= 2, f"PDF 页数应 ≥2（2 张幻灯片），实际 {pages}")
    full = "\n".join(texts)
    ctx.require("幻灯片" in full, f"PDF 文本未包含「幻灯片」；前 120 字：{full[:120]!r}")
    ctx.detail(f"fitz 页数={pages}（期望 2）；文本含「幻灯片」")
    if pages != 2:
        ctx.note(f"PDF 页数 {pages} 与幻灯片数 2 不一致（按用例判定 ≥2 通过）")
    if ctx.expected_engine and job.engine != ctx.expected_engine:
        ctx.note(f"首选引擎 {ctx.expected_engine} 未完成，实际由备用引擎 {job.engine} 完成（自动回退）")


def c06(ctx: CaseContext):
    ctx.expect("pptx", "png")
    src = ctx.sample("pptx", "演示.pptx")
    job = Job(src=str(src), target="png", output_dir=str(ctx.out_dir))
    ctx.run([job], "png", timeout=180)
    ctx.succeed(job)
    outs = ctx.outputs(job)
    ctx.require(len(outs) == 2, f"期望 2 张 PNG（每页一张），实际 {len(outs)} 个：{[p.name for p in outs]}")
    infos = []
    for p in outs:
        fmt, _mode, size = pil_info(p)
        ctx.require(fmt == "PNG", f"{p.name} 不是 PNG（PIL format={fmt!r}）")
        ctx.require(size[0] > 0 and size[1] > 0, f"{p.name} 尺寸无效：{size}")
        infos.append(f"{p.name}:{size[0]}x{size[1]}")
    ctx.detail("PNG 数量=2；PIL 可打开：" + "；".join(infos))


def c07(ctx: CaseContext):
    ctx.expect("pdf", "png")
    src = ctx.sample("pdf", "报告.pdf")
    job = Job(src=str(src), target="png", output_dir=str(ctx.out_dir))
    ctx.run([job], "png", timeout=120)
    ctx.succeed(job)
    outs = ctx.outputs(job)
    ctx.require(len(outs) == 2, f"2 页 PDF 应输出 2 张 PNG，实际 {len(outs)} 个：{[p.name for p in outs]}")
    infos = []
    for p in outs:
        fmt, _mode, size = pil_info(p)
        ctx.require(fmt == "PNG", f"{p.name} 不是 PNG（PIL format={fmt!r}）")
        ctx.require(size[0] > 0 and size[1] > 0, f"{p.name} 尺寸无效：{size}")
        infos.append(f"{p.name}:{size[0]}x{size[1]}")
    ctx.detail("PNG 数量=2；PIL 可打开：" + "；".join(infos))


def c08a(ctx: CaseContext):
    ctx.expect("pdf", "txt")
    src = ctx.sample("pdf", "报告.pdf")
    job = Job(src=str(src), target="txt", output_dir=str(ctx.out_dir))
    ctx.run([job], "txt", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "txt")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    kw = _first_kw(text, ("Hello PDF", "测试"))
    ctx.require(bool(kw), f"txt 未包含「Hello PDF」或「测试」：{text[:100]!r}")
    ctx.detail(f"UTF-8 文本 {len(text)} 字符；含「{kw}」")


def c08b(ctx: CaseContext):
    ctx.expect("pdf", "md")
    src = ctx.sample("pdf", "报告.pdf")
    job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "md")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    kw = _first_kw(text, ("Hello PDF", "测试"))
    ctx.require(bool(kw), f"md 未包含「Hello PDF」或「测试」：{text[:100]!r}")
    ctx.detail(f"UTF-8 文本 {len(text)} 字符；含「{kw}」")
    if ctx.expected_engine and job.engine != ctx.expected_engine:
        ctx.note(f"实际引擎 {job.engine}（MarkItDown 未完成时 PyMuPDF 为备用引擎，矩阵允许）")


# ==========================================================================
# 2) PDF 合并 / 拆分 / 多图→PDF：C09 – C11
# ==========================================================================
def c09(ctx: CaseContext):
    ctx.expect("png", "pdf")
    src1 = ctx.sample("png1", "图1.png")
    src2 = ctx.sample("jpg2", "图2.jpg")
    jobs = [
        Job(src=str(src1), target="pdf", output_dir=str(ctx.out_dir)),
        Job(src=str(src2), target="pdf", output_dir=str(ctx.out_dir)),
    ]
    ctx.run(jobs, "pdf", merge=True, timeout=180, tag="multi_image_pdf")
    for i, job in enumerate(jobs, 1):
        ctx.require(job.status == job_mod.SUCCESS, f"merge 中第 {i} 个 job 期望 success，实际 {job.status}：{_short(job.message, 300)}")
        ctx.require(bool(job.outputs), f"merge 中第 {i} 个 job.outputs 为空")
    ctx.require(
        [str(p) for p in jobs[0].outputs] == [str(p) for p in jobs[1].outputs],
        "merge=True 时各成员 job.outputs 应指向同一合并产物",
    )
    outs = ctx.outputs(jobs[0])
    ctx.require(len(outs) == 1, f"合并应只输出 1 个 PDF，实际 {len(outs)} 个：{[p.name for p in outs]}")
    pdf = outs[0]
    ctx.require(pdf.is_file() and pdf.stat().st_size > 0, f"合并产物不存在或为空：{pdf}")
    ctx.require(pdf.suffix.lower() == ".pdf", f"合并产物应为 .pdf：{pdf.name}")
    pages, _texts = pdf_pages_text(pdf)
    ctx.require(pages == 2, f"合并 PDF 页数应 ==2，实际 {pages}")
    rects = pdf_page_rects(pdf)
    ctx.require(
        rects[0][0] > rects[0][1] and rects[1][1] > rects[1][0],
        "页序/尺寸不符：队列 [图1.png(240x160 横), 图2.jpg(200x300 竖)] 应得到 横→竖 两页，"
        f"实际页尺寸(pts)={rects}",
    )
    ctx.detail(f"fitz 页数=2；页面尺寸(pts)：p1={rects[0]}（横）、p2={rects[1]}（竖）→ 顺序与队列 [图1.png, 图2.jpg] 一致；大小={pdf.stat().st_size}B")


def c10(ctx: CaseContext):
    ctx.expect("pdf", "pdf")
    src1 = ctx.sample("pdf", "报告.pdf")
    src2 = ctx.sample("pdf2", "报告2.pdf")
    jobs = [
        Job(src=str(src1), target="pdf", output_dir=str(ctx.out_dir)),
        Job(src=str(src2), target="pdf", output_dir=str(ctx.out_dir)),
    ]
    ctx.run(jobs, "pdf", merge=True, timeout=180, tag="pdf_merge")
    for i, job in enumerate(jobs, 1):
        ctx.require(job.status == job_mod.SUCCESS, f"merge 中第 {i} 个 job 期望 success，实际 {job.status}：{_short(job.message, 300)}")
    outs = ctx.outputs(jobs[0])
    ctx.require(len(outs) == 1, f"PDF 合并应只输出 1 个 PDF，实际 {len(outs)} 个：{[p.name for p in outs]}")
    pdf = outs[0]
    ctx.require(pdf.is_file() and pdf.stat().st_size > 0, f"合并产物不存在或为空：{pdf}")
    pages, texts = pdf_pages_text(pdf)
    ctx.require(pages == 4, f"2 页 + 2 页合并应 ==4 页，实际 {pages}")
    joined = [" ".join(t.split()) for t in texts]
    ctx.require("Hello PDF" in joined[0] and "Second page" in joined[1],
                f"合并顺序不符：前两页应为 报告.pdf 的 Hello PDF / Second page，实际 {joined[:2]}")
    ctx.require("Hello PDF" in joined[2] and "Second page" in joined[3],
                f"合并顺序不符：后两页应为 报告2.pdf 的 Hello PDF / Second page，实际 {joined[2:]}")
    ctx.detail("fitz 页数=4；页文本顺序：Hello PDF / Second page / Hello PDF / Second page；大小="
               f"{pdf.stat().st_size}B")


def c11(ctx: CaseContext):
    ctx.expect("pdf", "pdf_split")
    src = ctx.sample("pdf", "报告.pdf")
    job = Job(src=str(src), target="pdf_split", output_dir=str(ctx.out_dir))
    ctx.run([job], "pdf_split", timeout=120)
    ctx.succeed(job)
    outs = ctx.outputs(job)
    ctx.require(len(outs) == 2, f"2 页 PDF 拆分应输出 2 个 PDF，实际 {len(outs)} 个：{[p.name for p in outs]}")
    per_page = []
    texts = []
    for p in outs:
        ctx.require(p.suffix.lower() == ".pdf", f"拆分产物应为 .pdf：{p.name}")
        ctx.require(p.is_file() and p.stat().st_size > 0, f"拆分产物不存在或为空：{p.name}")
        n, t = pdf_pages_text(p)
        per_page.append(n)
        texts.append(" ".join(" ".join(t).split()))
    ctx.require(per_page == [1, 1], f"拆分后每个 PDF 应各 1 页，实际 {per_page}")
    ctx.require("Hello PDF" in texts[0] and "Second page" in texts[1],
                f"拆分顺序不符：期望 [Hello PDF, Second page]，实际 {texts}")
    ctx.detail(f"输出 2 个 PDF，页数={per_page}；顺序：Hello PDF / Second page")


# ==========================================================================
# 3) Markdown 转换：C12 – C15
# ==========================================================================
def c12a(ctx: CaseContext):
    ctx.expect("docx", "md")
    src = ctx.sample("docx", "测试 文档.docx")
    job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "md")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    kw = _first_kw(text, ("测试标题一", "测试", "格式转换"))
    ctx.require(bool(kw), f"md 未包含可读关键词（测试标题一/测试/格式转换）：{text[:120]!r}")
    ctx.require(job.engine == "MarkItDown", f"该用例要求走 MarkItDown，实际引擎为 {job.engine!r}")
    ctx.detail(f"MarkItDown md：{len(text)} 字符；含「{kw}」")


def c12b(ctx: CaseContext):
    ctx.expect("html", "md")
    src = ctx.sample("html", "网页.html")
    job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "md")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    kw = _first_kw(text, ("网页标题", "网页", "格式转换", "测试"))
    ctx.require(bool(kw), f"md 未包含可读关键词（网页/标题等）：{text[:120]!r}")
    ctx.require(job.engine == "MarkItDown", f"该用例要求走 MarkItDown，实际引擎为 {job.engine!r}")
    ctx.detail(f"MarkItDown md：{len(text)} 字符；含「{kw}」")


def c12c(ctx: CaseContext):
    ctx.expect("pdf", "md")
    src = ctx.sample("pdf", "报告.pdf")
    job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "md")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    kw = _first_kw(text, ("Hello PDF", "测试"))
    ctx.require(bool(kw), f"md 未包含「Hello PDF」或「测试」：{text[:120]!r}")
    ctx.require(job.engine == "MarkItDown", f"该用例要求走 MarkItDown，实际引擎为 {job.engine!r}")
    ctx.detail(f"MarkItDown md：{len(text)} 字符；含「{kw}」")


def c13(ctx: CaseContext):
    ctx.expect("epub", "md")
    src = ctx.sample("epub", "小册子.epub")
    job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "md")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    kw = _first_kw(text, ("说明", "格式转换", "测试", "小册子"))
    ctx.detail(f"md {len(text)} 字符" + (f"；含「{kw}」" if kw else "（未检出关键词，按用例仅校验非空）"))


def c14a(ctx: CaseContext):
    ctx.expect("md", "docx")
    src = ctx.sample("md", "说明.md")
    job = Job(src=str(src), target="docx", output_dir=str(ctx.out_dir))
    ctx.run([job], "docx", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "docx")
    from docx import Document
    doc = Document(str(out))
    paras = [p.text for p in doc.paragraphs]
    full = "\n".join(paras)
    ctx.require(bool(full.strip()), f"python-docx 打开 {out.name} 后无段落文本")
    kw = _first_kw(full, ("说明", "格式转换", "测试"))
    ctx.require(bool(kw), f"docx 段落未含可读关键词：{full[:120]!r}")
    ctx.require(job.engine == "Pandoc", f"md→docx 期望 Pandoc，实际引擎 {job.engine!r}")
    ctx.detail(f"python-docx 打开：段落={len(paras)}；含「{kw}」")


def c14b(ctx: CaseContext):
    ctx.expect("md", "html")
    src = ctx.sample("md", "说明.md")
    job = Job(src=str(src), target="html", output_dir=str(ctx.out_dir))
    ctx.run([job], "html", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "html")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    kw = _first_kw(text, ("说明", "格式转换", "测试"))
    ctx.require(bool(kw), f"html 未含可读关键词：{text[:160]!r}")
    ctx.require(job.engine == "Pandoc", f"md→html 期望 Pandoc，实际引擎 {job.engine!r}")
    ctx.detail(f"html {len(text)} 字符；含「{kw}」")


def c15(ctx: CaseContext):
    ctx.expect("md", "pdf")
    src = ctx.sample("md", "说明.md")
    job = Job(src=str(src), target="pdf", output_dir=str(ctx.out_dir))
    ctx.run([job], "pdf", timeout=180)
    ctx.succeed(job)
    pdf = ctx.one_output(job, "pdf")
    pages, texts = pdf_pages_text(pdf)
    ctx.require(pages >= 1, f"fitz 页数应 ≥1，实际 {pages}")
    full = "\n".join(texts)
    kw = _first_kw(full, ("格式转换", "测试", "说明"))
    ctx.require(bool(kw), f"PDF 文本未含中文关键词（格式转换/测试/说明）；前 120 字：{full[:120]!r}")
    ctx.require(job.engine == "Pandoc", f"md→pdf 期望 Pandoc（内部 Pandoc→docx→LibreOffice），实际引擎 {job.engine!r}")
    ctx.detail(f"fitz 页数={pages}；文本含「{kw}」；引擎=Pandoc（Pandoc→docx→LibreOffice）")


# ==========================================================================
# 4) 数据互转：C16a – C16e
# ==========================================================================
def c16a(ctx: CaseContext):
    ctx.expect("csv", "json")
    src = ctx.sample("csv", "数据.csv")
    job = Job(src=str(src), target="json", output_dir=str(ctx.out_dir))
    ctx.run([job], "json", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "json")
    raw = out.read_text(encoding="utf-8")
    ctx.require(bool(raw.strip()), f"{out.name} 内容为空")
    ctx.require("张三" in raw, "json 文本没有未转义的中文「张三」")
    ctx.require("\\u5f20" not in raw.lower() and "\\u" not in raw,
                "json 文本出现 \\uXXXX 转义（应 ensure_ascii=False）")
    data = json.loads(raw)
    ctx.require(isinstance(data, list) and len(data) == 2, f"json 应为 2 行 list[dict]，实际 {type(data).__name__} 长度 {len(data) if isinstance(data, list) else '—'}")
    src_rows = read_csv_rows(src)
    header = src_rows[0]
    expected = [dict(zip(header, row)) for row in src_rows[1:] if any(str(c) != "" for c in row)]
    actual = [{str(k): str(v) for k, v in item.items()} for item in data]
    ctx.require(actual == expected, f"json 与 数据.csv 值不一致：期望 {expected}，实际 {actual}")
    ctx.detail(f"json.loads：2 行；与 数据.csv 值完全一致；中文未转义（无 \\u 序列）")


def c16b(ctx: CaseContext):
    ctx.expect("json", "xlsx")
    src = ctx.sample("json", "数据.json")
    job = Job(src=str(src), target="xlsx", output_dir=str(ctx.out_dir))
    ctx.run([job], "xlsx", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "xlsx")
    from openpyxl import load_workbook
    wb = load_workbook(str(out), read_only=True, data_only=True)
    try:
        rows = [["" if v is None else str(v) for v in row] for row in wb.active.iter_rows(values_only=True)]
    finally:
        wb.close()
    ctx.require(bool(rows), f"openpyxl 打开 {out.name} 后无数据")
    src_data = json.loads(src.read_text(encoding="utf-8"))
    header_expected = list(src_data[0].keys())
    ctx.require(rows[0][:len(header_expected)] == header_expected,
                f"表头不一致：期望 {header_expected}，实际 {rows[0]}")
    data_rows = [r[:len(header_expected)] for r in rows[1:] if any(str(c).strip() for c in r)]
    expected_rows = [[str(item.get(k, "")) for k in header_expected] for item in src_data]
    ctx.require(data_rows == expected_rows, f"xlsx 与 数据.json 值不一致：期望 {expected_rows}，实际 {data_rows}")
    ctx.detail(f"openpyxl 读回：行数={len(data_rows)}；表头={header_expected}；值与 数据.json 一致")


def c16c(ctx: CaseContext):
    ctx.expect("xlsx", "json")
    src = ctx.sample("xlsx", "表格.xlsx")
    job = Job(src=str(src), target="json", output_dir=str(ctx.out_dir))
    ctx.run([job], "json", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "json")
    raw = out.read_text(encoding="utf-8")
    ctx.require("张三" in raw, "json 文本没有未转义的中文「张三」")
    ctx.require("\\u5f20" not in raw.lower() and "\\u" not in raw,
                "json 文本出现 \\uXXXX 转义（应 ensure_ascii=False）")
    data = json.loads(raw)
    expected = [{"姓名": "张三", "数值": "12"}, {"姓名": "李四", "数值": "34"}]
    actual = [{str(k): str(v) for k, v in item.items()} for item in data]
    ctx.require(actual == expected, f"xlsx→json 值不一致：期望 {expected}，实际 {actual}")
    ctx.detail("json.loads：2 行（张三/12、李四/34）；与 表格.xlsx 一致；中文未转义")


def c16d(ctx: CaseContext):
    ctx.expect("csv", "xml")
    src = ctx.sample("csv", "数据.csv")
    job = Job(src=str(src), target="xml", output_dir=str(ctx.out_dir))
    ctx.run([job], "xml", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "xml")
    raw = out.read_text(encoding="utf-8")
    ctx.require("张三" in raw, "xml 文本没有未转义的中文「张三」")
    import xml.etree.ElementTree as ET
    root = ET.fromstring(raw)
    ctx.require(root.tag == "rows", f"xml 根元素应为 <rows>，实际 <{root.tag}>")
    rows = []
    for row in root.findall("row"):
        fields = row.findall("field")
        if fields:
            rows.append({f.get("name", ""): (f.text or "") for f in fields})
        else:
            rows.append({child.tag: (child.text or "") for child in row})
    src_rows = read_csv_rows(src)
    header = src_rows[0]
    expected = [dict(zip(header, row)) for row in src_rows[1:] if any(str(c) != "" for c in row)]
    ctx.require(rows == expected, f"xml 与 数据.csv 值不一致：期望 {expected}，实际 {rows}")
    ctx.detail(f"ElementTree 解析：{len(rows)} 行；字段值与 数据.csv 一致")


def c16e(ctx: CaseContext):
    ctx.expect("xml", "csv")
    src = ctx.sample("xml", "数据.xml")
    job = Job(src=str(src), target="csv", output_dir=str(ctx.out_dir))
    ctx.run([job], "csv", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "csv")
    rows = read_csv_rows(out)
    expected = [["name", "age"], ["张三", "12"], ["李四", "34"]]
    ctx.require(rows == expected, f"xml→csv 值不一致：期望 {expected}，实际 {rows}")
    ctx.detail("csv.reader（utf-8-sig）读回：表头 [name, age]；行 [张三,12]、[李四,34] 与原 XML 一致")


# ==========================================================================
# 5) 图片：C17a – C18
# ==========================================================================
def _image_case(ctx: CaseContext, key: str, label: str, target: str, suffix: str, expected_format: str):
    src = ctx.sample(key, label)
    ctx.expect(src.suffix.lower().lstrip("."), target)
    job = Job(src=str(src), target=target, output_dir=str(ctx.out_dir))
    ctx.run([job], target, timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, suffix)
    fmt, mode, size = pil_info(out)
    with _pil_image().open(str(src)) as im0:
        orig_size = im0.size
    ctx.require(size == orig_size, f"输出尺寸 {size} 与原图 {orig_size} 不一致")
    ctx.require(fmt == expected_format, f"输出格式应为 {expected_format}，实际 {fmt}（{out.name}）")
    ctx.detail(f"PIL 打开 {out.name}：{fmt} {size[0]}x{size[1]}，与原图尺寸一致")
    return job, out, fmt, mode, size


def c17a(ctx: CaseContext):
    _image_case(ctx, "jpg2", "图2.jpg", "png", "png", "PNG")


def c17b(ctx: CaseContext):
    _image_case(ctx, "png1", "图1.png", "webp", "webp", "WEBP")


def c17c(ctx: CaseContext):
    _image_case(ctx, "bmp4", "图4.bmp", "jpg", "jpg", "JPEG")


def c17d(ctx: CaseContext):
    Image = _pil_image()
    src = ctx.sample("transparent_png", "透明.png")
    with Image.open(str(src)) as im0:
        ctx.require(im0.mode == "RGBA", f"样本 透明.png 应为 RGBA，实际 {im0.mode}")
        corner = im0.getpixel((0, 0))
        ctx.require(isinstance(corner, tuple) and len(corner) == 4 and corner[3] == 0,
                    f"样本 透明.png 角点应为全透明，实际 {corner!r}")
    job, out, fmt, mode, size = _image_case(ctx, "transparent_png", "透明.png", "jpg", "jpg", "JPEG")
    ctx.require(mode == "RGB", f"透明 PNG→JPG 输出应为 RGB，实际 {mode}")
    with Image.open(str(out)) as im:
        px = im.getpixel((0, 0))
    ctx.require(all(c >= 245 for c in px[:3]), f"透明区域合成到白底失败：角点像素={px}（应接近白色 255,255,255）")
    ctx.detail(f"RGBA→JPEG：尺寸 {size[0]}x{size[1]} 保持一致；模式 RGB；透明角点像素={px}（白底合成正确）")


def c18(ctx: CaseContext):
    ctx.expect("jpg", "compress")
    src = ctx.sample("jpg2", "图2.jpg")
    job = Job(src=str(src), target="compress", output_dir=str(ctx.out_dir))
    ctx.run([job], "compress", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "jpg")
    fmt, _mode, size = pil_info(out)
    with _pil_image().open(str(src)) as im0:
        orig_size = im0.size
    ctx.require(fmt == "JPEG", f"压缩产物应为 JPEG，实际 {fmt}")
    ctx.require(size == orig_size, f"压缩后尺寸改变：{size} != 原图 {orig_size}")
    orig_bytes = src.stat().st_size
    out_bytes = out.stat().st_size
    ratio = out_bytes / orig_bytes * 100 if orig_bytes else 0.0
    ctx.detail(f"PIL 打开 JPEG {size[0]}x{size[1]}（尺寸不变）；体积 {orig_bytes}B → {out_bytes}B（{ratio:.1f}%）")
    if out_bytes > orig_bytes:
        ctx.note("压缩后体积未变小（按用例判定条件仍通过：尺寸相同且可打开；体积变化已如实记录）")


# ==========================================================================
# 6) 音视频：C19 – C22
# ==========================================================================
def c19(ctx: CaseContext):
    ctx.expect("mp4", "mp3")
    src = ctx.sample("mp4", "视频.mp4")
    job = Job(src=str(src), target="mp3", output_dir=str(ctx.out_dir))
    ctx.run([job], "mp3", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "mp3")
    info = ffprobe_info(out)
    streams = info.get("streams") or []
    audios = [s for s in streams if s.get("codec_type") == "audio"]
    videos = [s for s in streams if s.get("codec_type") == "video"]
    ctx.require(len(audios) >= 1, f"mp3 中未发现音频流：{streams}")
    ctx.require(not videos, f"mp3 不应包含视频流：{streams}")
    dur = _duration(info)
    ctx.require(dur is not None and 1.0 <= dur <= 2.5, f"音频时长应≈1.5s（允许 1.0–2.5s），实际 {dur}")
    ctx.detail(f"ffprobe 可读：音频流={len(audios)}（{audios[0].get('codec_name')}）；时长={dur:.2f}s；大小={out.stat().st_size}B")


def c20a(ctx: CaseContext):
    ctx.expect("wav", "mp3")
    src = ctx.sample("wav", "声音.wav")
    job = Job(src=str(src), target="mp3", output_dir=str(ctx.out_dir))
    ctx.run([job], "mp3", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "mp3")
    info = ffprobe_info(out)
    streams = info.get("streams") or []
    audios = [s for s in streams if s.get("codec_type") == "audio"]
    ctx.require(len(audios) >= 1, f"mp3 中未发现音频流：{streams}")
    dur = _duration(info)
    ctx.require(dur is not None and 0.5 <= dur <= 2.0, f"wav→mp3 时长应≈1.0s，实际 {dur}")
    ctx.detail(f"ffprobe 可读：音频流={len(audios)}（{audios[0].get('codec_name')}）；时长={dur:.2f}s；产物={out.name}")


def c20b(ctx: CaseContext):
    ctx.expect("mp3", "flac")
    prev = OUT_ROOT / "C20a" / "声音.mp3"
    if not prev.is_file() or prev.stat().st_size == 0:
        ctx.skip("依赖 C20a 的产物 samples/out/C20a/声音.mp3 不存在（C20a 失败或被 --fast 跳过）")
    job = Job(src=str(prev), target="flac", output_dir=str(ctx.out_dir))
    ctx.run([job], "flac", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "flac")
    info = ffprobe_info(out)
    streams = info.get("streams") or []
    audios = [s for s in streams if s.get("codec_type") == "audio"]
    ctx.require(len(audios) >= 1, f"flac 中未发现音频流：{streams}")
    fmt_name = str((info.get("format") or {}).get("format_name") or "")
    ctx.require("flac" in fmt_name.lower() or audios[0].get("codec_name") == "flac",
                f"产物不是 FLAC：format={fmt_name!r}, codec={audios[0].get('codec_name')!r}")
    dur = _duration(info)
    ctx.require(dur is not None and 0.5 <= dur <= 2.0, f"mp3→flac 时长应≈1.0s，实际 {dur}")
    ctx.detail(f"以 C20a 产物 声音.mp3 为源；ffprobe 可读：音频流={audios[0].get('codec_name')}；时长={dur:.2f}s；format={fmt_name}")


def c21(ctx: CaseContext):
    ctx.expect("mp4", "gif")
    src = ctx.sample("mp4", "视频.mp4")
    job = Job(src=str(src), target="gif", output_dir=str(ctx.out_dir))
    ctx.run([job], "gif", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "gif")
    fmt, _mode, size = pil_info(out)
    ctx.require(fmt == "GIF", f"产物应为 GIF，实际 {fmt}")
    ctx.require(size[0] > 0 and size[1] > 0, f"GIF 尺寸无效：{size}")
    Image = _pil_image()
    with Image.open(str(out)) as im:
        frames = int(getattr(im, "n_frames", 1) or 1)
    ctx.require(frames >= 1, f"GIF 帧数应 ≥1，实际 {frames}")
    ctx.detail(f"PIL 打开 GIF：{size[0]}x{size[1]}，帧数={frames}，大小={out.stat().st_size}B")


def c22(ctx: CaseContext):
    ctx.expect("mp4", "mkv")
    src = ctx.sample("mp4", "视频.mp4")
    job = Job(src=str(src), target="mkv", output_dir=str(ctx.out_dir))
    ctx.run([job], "mkv", timeout=180)
    ctx.succeed(job)
    out = ctx.one_output(job, "mkv")
    info = ffprobe_info(out)
    streams = info.get("streams") or []
    videos = [s for s in streams if s.get("codec_type") == "video"]
    ctx.require(len(videos) >= 1, f"mkv 中未发现视频流：{streams}")
    dur = _duration(info)
    ctx.detail(f"ffprobe 可读：视频流={len(videos)}（{videos[0].get('codec_name')}）；"
               f"时长={f'{dur:.2f}s' if dur is not None else '未知'}；大小={out.stat().st_size}B")


# ==========================================================================
# 7) 压缩包：C23a – C24
# ==========================================================================
def _extract_case(ctx: CaseContext, key: str, label: str):
    src = ctx.sample(key, label)
    ctx.expect(src.suffix.lower().lstrip("."), "extract")
    job = Job(src=str(src), target="extract", output_dir=str(ctx.out_dir))
    ctx.run([job], "extract", timeout=180)
    ctx.succeed(job)
    outs = ctx.outputs(job)
    ctx.require(len(outs) == 1, f"期望 1 个解压目录，实际 {len(outs)} 个：{[p.name for p in outs]}")
    outdir = outs[0]
    ctx.require(outdir.is_dir(), f"解压输出应为目录，实际 {outdir}（"
               + ("文件" if outdir.is_file() else "不存在") + "）")
    found = {}
    for f in sorted(outdir.rglob("*")):
        if f.is_file():
            found[f.relative_to(outdir).as_posix()] = f
    for name, content in make_samples.ARCHIVE_FILES.items():
        rels = [rel for rel in found if Path(rel).name == name]
        ctx.require(bool(rels), f"解压目录缺少 {name}；实际文件={sorted(found)}")
        text = found[rels[0]].read_text(encoding="utf-8")
        ctx.require(text == content, f"解压出的 {name} 内容不一致：{text!r} != {content!r}")
    ctx.detail(f"输出为目录 {outdir.name}/；文件={sorted(found)}；中文名与内容均正确")


def c23a(ctx: CaseContext):
    _extract_case(ctx, "zip", "样本.zip")


def c23b(ctx: CaseContext):
    _extract_case(ctx, "7z", "样本.7z")


def c24(ctx: CaseContext):
    ctx.expect("txt", "zip")
    src = ctx.sample("pack_src", "打包源.txt")
    job = Job(src=str(src), target="zip", output_dir=str(ctx.out_dir))
    ctx.run([job], "zip", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "zip")
    orig = src.read_bytes()
    with zipfile.ZipFile(str(out)) as zf:
        names = zf.namelist()
        matches = [n for n in names if Path(n).name == "打包源.txt"]
        ctx.require(bool(matches), f"zip 内未找到 打包源.txt；namelist={names}")
        data = zf.read(matches[0])
    ctx.require(data == orig, "zip 内 打包源.txt 内容与源文件字节不一致")
    ctx.detail(f"zipfile namelist={names}；打包源.txt 内容与源文件字节一致（{len(data)} 字节）")


# ==========================================================================
# 8) EXIF / MSG（可 SKIP）：C25 – C26
# ==========================================================================
def c25(ctx: CaseContext):
    ctx.expect("jpg", "md")
    src = ctx.samples.get("photo_jpg")
    if not src or not Path(src).is_file():
        ctx.skip("照片.jpg 未生成（Pillow EXIF 写入失败/不可用），EXIF→md 未测")
    src = Path(src)
    job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=120)
    if job.status != job_mod.SUCCESS:
        raise AssertionError(f"照片.jpg→md 失败（status={job.status}）：{_short(job.message, 400)}")
    out = ctx.one_output(job, "md")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    markers = [
        make_samples.EXIF_MAKE, make_samples.EXIF_MODEL, make_samples.EXIF_DATETIME,
        make_samples.EXIF_DESCRIPTION, "Make", "Model", "DateTime",
    ]
    found = [m for m in markers if m in text]
    ctx.require(bool(found), f"md 中未找到 EXIF 字段/值（MarkItDown 需要 exiftool 才能提取 EXIF）；"
                             f"md 内容前 200 字：{text[:200]!r}")
    ctx.detail(f"md 长度={len(text)}；命中 EXIF 标记={found[:4]}；MarkItDown 本地转换（未启用 LLM）")


def c26(ctx: CaseContext):
    ctx.expect("msg", "md")
    ctx.skip("无法生成 .msg 样本（未安装 Outlook，且不伪造）；MarkItDown 的 msg→md 未测（不阻塞 v1）")


# ==========================================================================
# 边界用例 B1 – B9
# ==========================================================================
def b1(ctx: CaseContext):
    src0 = ctx.sample("cn_space_txt", "中文 空格 名称.txt")
    cn_dir = ctx.out_dir / "边界 中文 目录"
    cn_dir.mkdir(parents=True, exist_ok=True)
    src = cn_dir / "中文 空格 名称.txt"
    shutil.copyfile(str(src0), str(src))
    ctx.expect("txt", "md")
    job = Job(src=str(src), target="md", output_dir=str(cn_dir))
    ctx.run([job], "md", timeout=120)
    ctx.succeed(job)
    out = ctx.one_output(job, "md")
    ctx.require(out.parent.resolve() == cn_dir.resolve(),
                f"输出应位于带中文空格的目录 {cn_dir}，实际 {out.parent}")
    text = out.read_text(encoding="utf-8")
    ctx.require(bool(text.strip()), f"{out.name} 内容为空")
    ctx.require("中文" in text or "空格" in text, f"md 未含预期中文内容：{text[:100]!r}")
    ctx.detail(f"输入={src.relative_to(ctx.out_dir).as_posix()}；输出={out.relative_to(ctx.out_dir).as_posix()}；"
               f"中文内容可读；目录名含空格与中文")


def b2(ctx: CaseContext):
    src = ctx.sample("png1", "图1.png")
    ctx.expect("png", "jpg")
    existing = ctx.out_dir / "图1.jpg"
    placeholder = b"PRE-EXISTING-JPG-CONTENT-B2-TEST\r\n" + bytes(range(64))
    existing.write_bytes(placeholder)
    before = hashlib.sha256(existing.read_bytes()).hexdigest()
    job = Job(src=str(src), target="jpg", output_dir=str(ctx.out_dir))
    ctx.run([job], "jpg", timeout=120)
    ctx.succeed(job)
    after_bytes = existing.read_bytes()
    after = hashlib.sha256(after_bytes).hexdigest()
    ctx.require(after == before, f"预置的 图1.jpg 被修改/覆盖（sha256 {before[:12]} → {after[:12]}）")
    ctx.require(after_bytes == placeholder, "预置的 图1.jpg 内容发生变化")
    outs = ctx.outputs(job)
    ctx.require(len(outs) == 1, f"期望 1 个新输出，实际 {len(outs)} 个：{[p.name for p in outs]}")
    new = outs[0]
    ctx.require(new.resolve() != existing.resolve(), "job.outputs 指向了预置的原文件（应指向新文件）")
    ctx.require(new.name == "图1 (1).jpg" or "(1)" in new.name,
                f"重名输出应为 图1 (1).jpg（或含 (1)），实际 {new.name}")
    ctx.require(new.is_file(), f"job.outputs 指向的新文件不存在：{new}")
    fmt, _mode, size = pil_info(new)
    ctx.require(fmt == "JPEG", f"新文件不是 JPEG：{fmt}")
    ctx.detail(f"预置 图1.jpg 哈希不变（sha256 {before[:12]}…）；新文件={new.name}；PIL 打开 {size[0]}x{size[1]}；"
               f"job.outputs[0]={new.name}")


def b3(ctx: CaseContext):
    broken = ctx.sample("broken_docx", "损坏.docx")
    good = ctx.sample("docx", "测试 文档.docx")
    ctx.expect("docx", "pdf")
    jobs = [
        Job(src=str(broken), target="pdf", output_dir=str(ctx.out_dir)),
        Job(src=str(good), target="pdf", output_dir=str(ctx.out_dir)),
    ]
    # 两个 docx→pdf 任务：每个都可能先等 office_com 90s 超时再由 LibreOffice 处理，给足总上限
    ctx.run(jobs, "pdf", timeout=330, tag="broken_then_good")
    bad_job, good_job = jobs
    ctx.require(bad_job.status == job_mod.FAILED,
                f"损坏文件应 failed，实际 status={bad_job.status}，message={bad_job.message!r}，outputs={bad_job.outputs}")
    ctx.require(bool(bad_job.message and bad_job.message.strip()), "损坏文件失败但 message 为空")
    ctx.require(_has_cjk(bad_job.message), f"失败 message 不含中文：{bad_job.message!r}")
    ctx.require(good_job.status == job_mod.SUCCESS,
                f"第 2 个文件（测试 文档.docx→pdf）应 success，实际 status={good_job.status}：{_short(good_job.message, 300)}")
    outs = ctx.outputs(good_job)
    ctx.require(len(outs) == 1, f"第 2 个文件应输出 1 个 PDF，实际 {len(outs)} 个")
    pages, _texts = pdf_pages_text(outs[0])
    ctx.require(pages >= 1, f"第 2 个文件产出的 PDF 页数应 ≥1，实际 {pages}")
    parts = list(ctx.out_dir.glob(".~fmtconv_*.part"))
    ctx.require(not parts, f"输出目录残留 .part 文件：{[p.name for p in parts]}")
    ctx.detail(f"损坏.docx→pdf：failed，message=「{_short(bad_job.message, 70)}」（含中文）；"
               f"第 2 个文件 success（PDF {pages} 页，引擎 {good_job.engine}）；队列继续；无 .part 残留")


def b4(ctx: CaseContext):
    src = ctx.sample("empty_txt", "0字节.txt")
    ctx.expect("txt", "md")
    ctx.require(src.stat().st_size == 0, f"0字节.txt 实际大小 {src.stat().st_size} 字节（应为 0）")
    job = Job(src=str(src), target="md", output_dir=str(ctx.out_dir))
    ctx.run([job], "md", timeout=60)
    ctx.require(job.status == job_mod.FAILED, f"0 字节文件应 failed，实际 {job.status}：{_short(job.message, 200)}")
    ctx.require("空" in (job.message or ""), f"失败说明应含「空」，实际：{job.message!r}")
    ctx.require(not job.outputs, f"失败任务不应有产物，实际 outputs={job.outputs}")
    ctx.detail(f"status=failed；message=「{job.message}」；无产物")


def b5(ctx: CaseContext):
    ctx.expect("txt", "md")
    inputs_dir = ctx.out_dir / "批量输入"
    inputs_dir.mkdir(parents=True, exist_ok=True)
    numbers = ["一", "二", "三", "四", "五", "六", "七", "八"]
    jobs = []
    for i, cn in enumerate(numbers, 1):
        p = inputs_dir / f"批量{cn}.txt"
        p.write_text(f"批量转换测试第 {i} 个文件\n编号 {i} 中文内容\n", encoding="utf-8", newline="\n")
        jobs.append(Job(src=str(p), target="md", output_dir=str(ctx.out_dir)))
    returned, runner = ctx.run(jobs, "md", timeout=240, tag="batch8")
    ctx.require(runner.finished is True, "runner.finished 应为 True")
    ctx.require(runner.is_busy() is False, "runner 结束后 is_busy() 应为 False")
    ctx.require(runner.total == 8, f"runner.total 应为 8，实际 {runner.total}")
    statuses = [j.status for j in jobs]
    ctx.require(all(s == job_mod.SUCCESS for s in statuses), f"8 个任务应全部 success，实际 {statuses}")
    all_outputs = []
    for i, job in enumerate(jobs, 1):
        outs = ctx.outputs(job)
        ctx.require(len(outs) == 1, f"第 {i} 个任务应输出 1 个 md，实际 {len(outs)} 个")
        out = outs[0]
        ctx.require(out.is_file() and out.stat().st_size > 0, f"第 {i} 个产物不存在或为空：{out}")
        text = out.read_text(encoding="utf-8")
        ctx.require(f"第 {i} 个文件" in text or f"编号 {i}" in text,
                    f"{out.name} 内容未含编号 {i}：{text[:80]!r}")
        all_outputs.append(str(out))
    ctx.require(len(set(all_outputs)) == 8, f"8 个任务应各有不同产物，实际 {len(set(all_outputs))} 个")
    ctx.require(abs(float(runner.overall) - 1.0) < 1e-9, f"runner.overall 结束后应=1.0，实际 {runner.overall}")
    ctx.detail(f"8 个 txt→md 全部 success；runner.finished=True；total=8；index={runner.index}；"
               f"overall={float(runner.overall):.2f}；8 个产物各自内容含编号")


def b6(ctx: CaseContext):
    ctx.expected_engine = ""
    ctx.target = "(registry.common_targets)"
    ctx.method = "registry_check"
    registry.invalidate()
    # 断言项：mp3 与 png 目标集合无交集（zip 已不进普通目标下拉；mp3 无图片/PDF/MD 目标）
    mp3_targets = registry.targets("mp3")
    png_targets = registry.targets("png")
    empty_common = registry.common_targets(["mp3", "png"])
    # 说明性记录（不计 FAIL）：png+csv 有共同 md/pdf，是名实相符的共同目标，不算设计缺陷
    csv_targets = registry.targets("csv")
    png_csv_common = registry.common_targets(["png", "csv"])
    ctx.extra = {
        "mp3_targets": mp3_targets,
        "png_targets": png_targets,
        "csv_targets": csv_targets,
        "common_targets_mp3_png": empty_common,
        "common_targets_png_csv": png_csv_common,
    }
    ctx.detail(f"registry.common_targets(['mp3','png']) = {empty_common}"
               f"（mp3 目标={mp3_targets}；png 目标={png_targets}）")
    if png_csv_common:
        sources = []
        for t in png_csv_common:
            try:
                png_engines = [e.name or e.id for e in registry.engines_for("png", t)]
                csv_engines = [e.name or e.id for e in registry.engines_for("csv", t)]
            except Exception as exc:  # noqa: BLE001
                png_engines, csv_engines = [f"查询异常：{exc}"], []
            sources.append(f"{t}（png→{t}：{'/'.join(png_engines) or '无'}；csv→{t}：{'/'.join(csv_engines) or '无'}）")
        ctx.detail("说明性记录（不计 FAIL）：registry.common_targets(['png','csv']) = "
                   f"{png_csv_common} —— 交集来源 " + "；".join(sources) +
                   "，均为名实相符的可用引擎链支持的真实共同目标，不算设计缺陷")
    else:
        ctx.detail("说明性记录：registry.common_targets(['png','csv']) 也为空")
    ctx.require(not empty_common,
                f"registry.common_targets(['mp3','png']) 应为空（mp3 与 png 目标无交集），实际 {empty_common}")
    ctx.detail("mp3 与 png 的共同目标为空：符合「混合类型无共同目标 → 开始/目标下拉禁用并提示」的设计预期")


def b7(ctx: CaseContext):
    src = ctx.samples.get("long_mp4")
    if not src or not Path(src).is_file():
        ctx.skip("长视频.mp4 未生成（ffmpeg 不可用），无法测取消")
    ctx.expect("mp4", "webm")
    ctx.method = "runner_cancel"
    job = Job(src=str(src), target="webm", output_dir=str(ctx.out_dir))
    ctx.jobs.append(job)
    runner = ConversionRunner(log_fn=lambda level, msg: ctx.logs.append(f"{level} {msg}"))
    t_start = time.monotonic()
    started = runner.start([job], "webm", merge=False)
    ctx.require(started, "runner.start 返回 False")
    time.sleep(0.3)
    t_cancel = time.monotonic()
    runner.cancel()
    runner.join(60.0)
    waited = time.monotonic() - t_cancel
    total_elapsed = time.monotonic() - t_start
    busy = runner.is_busy()
    info = {
        "tag": "cancel", "target": "webm", "merge": False, "cancel_after_s": 0.3,
        "join_timeout_s": 60.0, "elapsed_s": round(total_elapsed, 3),
        "waited_after_cancel_s": round(waited, 3),
        "finished": bool(runner.finished), "running": bool(runner.running), "is_busy": busy,
        "cancelled": bool(runner.cancelled), "total": runner.total, "index": runner.index,
        "overall": round(float(runner.overall or 0.0), 4),
    }
    ctx.runner_infos.append(info)
    ctx.require(not busy and runner.finished,
                f"取消后 runner 在 60s 内未结束（finished={runner.finished}, busy={busy}）")
    ctx.require(job.status in (job_mod.CANCELLED, job_mod.SUCCESS),
                f"取消后 job.status 应为 cancelled 或 success（若已完成），实际 {job.status}：{_short(job.message, 300)}")
    leftovers = [p.name for p in ctx.out_dir.glob(".~fmtconv_*.part")]
    ctx.require(not leftovers, f"输出目录残留 .part 文件：{leftovers}")
    tmp_root = ROOT / "tmp"
    scratch_left = []
    if tmp_root.is_dir():
        try:
            scratch_left = [p.name for p in tmp_root.iterdir()
                            if p.is_dir() and p.name.startswith(job.id + "_")]
        except OSError:
            pass
    ctx.require(not scratch_left, f"临时目录 tmp/ 残留任务 scratch：{scratch_left}")
    if job.status == job_mod.CANCELLED:
        ctx.require(not job.outputs, f"已取消任务不应有产物，实际 {job.outputs}")
        ctx.detail(f"start 后 300ms cancel：job.status=cancelled；runner.cancelled={runner.cancelled}；"
                   f"cancel 后 {waited:.2f}s 结束（总 {total_elapsed:.2f}s）；无 .part / scratch 残留")
    else:
        ctx.detail(f"300ms 时任务已完成（status=success，总耗时 {total_elapsed:.2f}s）：太快未观察到取消；"
                   f"runner.cancelled={runner.cancelled}；无 .part / scratch 残留；产物={job.outputs}")
        ctx.note("任务在 300ms 内已完成，取消未来得及生效（用例允许：太快完成时记录为 success）")


def b8(ctx: CaseContext):
    src0 = ctx.sample("png1", "图1.png")
    deep = ctx.out_dir
    for i in range(1, 9):
        deep = deep / f"第{i}层中文目录"
    deep.mkdir(parents=True, exist_ok=True)
    src = deep / "图1.png"
    shutil.copyfile(str(src0), str(src))
    ctx.expect("png", "jpg")
    job = Job(src=str(src), target="jpg", output_dir=str(deep))
    ctx.run([job], "jpg", timeout=120, tag="deep8")
    if job.status == job_mod.SUCCESS:
        ctx.succeed(job)
        out = ctx.one_output(job, "jpg")
        fmt, _mode, size = pil_info(out)
        ctx.require(fmt == "JPEG", f"深目录产物不是 JPEG：{fmt}")
        ctx.require(size == (240, 160), f"深目录产物尺寸不符：{size}")
        ctx.detail(f"8 层中文子目录（完整路径 {len(str(out))} 字符）：转换成功；输出={out.relative_to(ctx.out_dir).as_posix()}；"
                   f"PIL 打开 {size[0]}x{size[1]}")
        return
    msg = job.message or ""
    indicators = ("路径", "过长", "长度", "MAX_PATH", "WinError 206", "too long", "文件" , "无法创建输出", "文件名")
    if _has_cjk(msg) and any(k in msg for k in indicators):
        ctx.note(f"深目录转换未成功，但给出清晰的中文错误（验收清单「正常或清晰报错」允许）：{_short(msg, 140)}")
        ctx.detail(f"status={job.status}；message=「{_short(msg, 160)}」（中文路径类错误）")
        return
    raise AssertionError(f"深目录转换失败且不是清晰的路径长度中文错误：status={job.status}，message={msg!r}")


def b9(ctx: CaseContext):
    src0 = ctx.sample("png1", "图1.png")
    ctx.expect("png", "jpg")

    # 第 1 部分：输出目录不存在 → Runner 自动创建
    new_out = ctx.out_dir / "新 建输出 目录" / "更深 一层"
    ctx.require(not new_out.exists(), f"前置条件失败：{new_out} 不应预先存在")
    job1 = Job(src=str(src0), target="jpg", output_dir=str(new_out))
    ctx.run([job1], "jpg", timeout=120, tag="auto_mkdir")
    ctx.succeed(job1)
    out1 = ctx.one_output(job1, "jpg")
    ctx.require(new_out.is_dir() and out1.parent.resolve() == new_out.resolve(),
                f"输出目录未自动创建或输出不在其中：{new_out} / {out1.parent}")
    fmt1, _m1, size1 = pil_info(out1)
    ctx.require(fmt1 == "JPEG" and size1 == (240, 160), f"自动创建目录产物异常：{fmt1} {size1}")
    ctx.detail(f"不存在的输出目录已自动创建：{new_out.relative_to(ctx.out_dir).as_posix()}/；产物 {out1.name}（PIL {size1[0]}x{size1[1]}）")

    # 第 2 部分：output_dir="" → 输出到源文件所在目录
    src_dir = ctx.out_dir / "源目录 测试"
    src_dir.mkdir(parents=True, exist_ok=True)
    src2 = src_dir / "图1.png"
    shutil.copyfile(str(src0), str(src2))
    job2 = Job(src=str(src2), target="jpg", output_dir="")
    ctx.run([job2], "jpg", timeout=120, tag="source_dir")
    ctx.succeed(job2)
    out2 = ctx.one_output(job2, "jpg")
    ctx.require(out2.parent.resolve() == src_dir.resolve(),
                f"output_dir='' 时输出应落在源文件目录 {src_dir}，实际 {out2.parent}")
    ctx.require(out2.name == "图1.jpg", f"输出到源目录的文件名应为 图1.jpg，实际 {out2.name}")
    fmt2, _m2, size2 = pil_info(out2)
    ctx.require(fmt2 == "JPEG" and size2 == (240, 160), f"源目录产物异常：{fmt2} {size2}")
    ctx.require(out2.parent.resolve() != BASIC_DIR.resolve(), "不应把测试产物写回 samples/basic")
    ctx.detail(f"output_dir='' → 输出到源文件目录：{out2.relative_to(ctx.out_dir).as_posix()}；未写入 samples/basic")


# ==========================================================================
# 用例清单
# ==========================================================================
CASES: list = [
    Case("C01", "docx→pdf（Word COM 首选，可回退 LibreOffice）", "engine", c01, heavy=True),
    Case("C02", "docx→pdf（仅 LibreOffice，直调引擎）", "engine", c02, heavy=True),
    Case("C03", "xlsx→pdf", "engine", c03, heavy=True),
    Case("C04a", "xlsx→csv", "engine", c04a),
    Case("C04b", "csv→xlsx", "engine", c04b),
    Case("C05", "pptx→pdf", "engine", c05, heavy=True),
    Case("C06", "pptx→png（每页）", "engine", c06, heavy=True),
    Case("C07", "pdf→png（多页）", "engine", c07),
    Case("C08a", "pdf→txt", "engine", c08a),
    Case("C08b", "pdf→md", "engine", c08b),
    Case("C09", "多图→一个 PDF（merge=True，顺序=队列）", "engine", c09),
    Case("C10", "PDF 合并（merge=True，页数=4）", "engine", c10),
    Case("C11", "PDF 拆分（pdf_split，每页一个 PDF）", "engine", c11),
    Case("C12a", "docx→md（MarkItDown）", "engine", c12a),
    Case("C12b", "html→md（MarkItDown）", "engine", c12b),
    Case("C12c", "pdf→md（MarkItDown）", "engine", c12c),
    Case("C13", "epub→md", "engine", c13),
    Case("C14a", "md→docx（Pandoc）", "engine", c14a),
    Case("C14b", "md→html（Pandoc）", "engine", c14b),
    Case("C15", "md→pdf（Pandoc→docx→LibreOffice）", "engine", c15, heavy=True),
    Case("C16a", "csv→json（中文不转义，值一致）", "engine", c16a),
    Case("C16b", "json→xlsx（值一致）", "engine", c16b),
    Case("C16c", "xlsx→json（中文不转义，值一致）", "engine", c16c),
    Case("C16d", "csv→xml（值一致）", "engine", c16d),
    Case("C16e", "xml→csv（值一致）", "engine", c16e),
    Case("C17a", "jpg→png（尺寸一致）", "engine", c17a),
    Case("C17b", "png→webp（尺寸一致）", "engine", c17b),
    Case("C17c", "bmp→jpg（尺寸一致）", "engine", c17c),
    Case("C17d", "透明 png→jpg（白底，尺寸一致）", "engine", c17d),
    Case("C18", "图片压缩（jpg→compress）", "engine", c18),
    Case("C19", "视频→mp3（提取音频）", "engine", c19, heavy=True),
    Case("C20a", "wav→mp3", "engine", c20a, heavy=True),
    Case("C20b", "mp3→flac（用 C20a 产物）", "engine", c20b, heavy=True),
    Case("C21", "视频→gif", "engine", c21, heavy=True),
    Case("C22", "视频→mkv", "engine", c22, heavy=True),
    Case("C23a", "zip 解压（extract）", "engine", c23a),
    Case("C23b", "7z 解压（extract）", "engine", c23b),
    Case("C24", "打包 zip（zip）", "engine", c24),
    Case("C25", "图片 EXIF→md（无 exiftool 时可能 SKIP/FAIL）", "engine", c25),
    Case("C26", "msg→md（无样本 → SKIP）", "engine", c26),
]

BOUNDARY: list = [
    Case("B1", "中文文件名 + 空格 + 中文目录（txt→md）", "boundary", b1),
    Case("B2", "目标文件已存在 → 加 (1)，不覆盖", "boundary", b2),
    Case("B3", "损坏文件失败并继续队列", "boundary", b3, heavy=True),
    Case("B4", "0 字节空文件 → failed 且说明含「空」", "boundary", b4),
    Case("B5", "批量 8 个 txt→md 全部 success（计数/结束）", "boundary", b5),
    Case("B6", "混合类型共同目标（mp3+png 交集为空；png+csv 仅作说明记录）", "boundary", b6),
    Case("B7", "中途取消（300ms cancel，60s 内结束，无 .part 残留）", "boundary", b7, heavy=True),
    Case("B8", "8 层中文深目录（png→jpg）", "boundary", b8),
    Case("B9", "输出目录自动创建 / output_dir='' 输出到源目录", "boundary", b9),
]


# ==========================================================================
# 执行与汇总
# ==========================================================================
def clean_case_dir(case_id: str) -> Path:
    """只清空 samples\\out 下本脚本自己的用例目录（安全校验后 rmtree）。"""
    OUT_ROOT.mkdir(parents=True, exist_ok=True)
    target = OUT_ROOT / case_id
    if target.name != case_id or target.parent.resolve() != OUT_ROOT.resolve():
        raise RuntimeError(f"拒绝清理非用例子目录：{target}")
    if target.exists():
        if target.is_dir() and not target.is_symlink():
            shutil.rmtree(target)
        else:
            target.unlink()
    target.mkdir(parents=True, exist_ok=True)
    return target


def collect_outputs(jobs) -> list:
    result = []
    seen = set()
    for job in jobs:
        for raw in (job.outputs or []):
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
                            size = f.stat().st_size
                            total += size
                            files.append({"path": str(f), "rel": f.relative_to(p).as_posix(), "size": size})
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


def execute_case(case: Case, samples: dict, fast: bool) -> dict:
    t0 = time.monotonic()
    ctx = CaseContext(case, OUT_ROOT / case.id, samples)
    result = "PASS"
    skip_reason = ""
    error = ""
    error_tb = ""
    try:
        clean_case_dir(case.id)
        if fast and case.heavy:
            raise SkipCase("fast 模式：跳过重型用例")
        case.func(ctx)
    except SkipCase as exc:
        result = "SKIP"
        skip_reason = str(exc)
    except Exception as exc:  # noqa: BLE001  单个用例异常不中断整套
        result = "FAIL"
        error = f"{type(exc).__name__}: {exc}"
        error_tb = traceback.format_exc(limit=12)

    jobs = []
    sources = []
    engines = []
    for job in ctx.jobs:
        jobs.append({
            "id": job.id,
            "src": job.src,
            "src_name": Path(job.src).name,
            "target": job.target,
            "status": job.status,
            "engine": job.engine,
            "message": job.message,
            "outputs": list(job.outputs or []),
            "extras": list(job.extras or []),
        })
        for raw in [job.src] + list(job.extras or []):
            if raw and str(raw) not in sources:
                sources.append(str(raw))
        if job.engine and job.engine not in engines:
            engines.append(job.engine)

    return {
        "id": case.id,
        "name": case.name,
        "section": case.section,
        "heavy": bool(case.heavy),
        "result": result,
        "target": ctx.target,
        "expected_engine": ctx.expected_engine,
        "actual_engine": " / ".join(engines),
        "method": ctx.method,
        "case_dir": str(OUT_ROOT / case.id),
        "source": sources,
        "jobs": jobs,
        "outputs": collect_outputs(ctx.jobs),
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


def collect_versions() -> dict:
    engines = []
    try:
        registry.invalidate()
        engines = registry.engines_info(refresh=True)
    except Exception as exc:  # noqa: BLE001
        engines = [{"error": f"{type(exc).__name__}: {exc}"}]
    libraries = {}
    for dist in ("pymupdf", "pillow", "openpyxl", "python-docx", "python-pptx", "markitdown",
                 "img2pdf", "pywin32", "pypdf", "beautifulsoup4", "lxml"):
        try:
            libraries[dist] = importlib.metadata.version(dist)
        except Exception:
            libraries[dist] = None
    return {
        "python": platform.python_version(),
        "python_implementation": platform.python_implementation(),
        "platform": platform.platform(),
        "executable": sys.executable,
        "engines": engines,
        "libraries": libraries,
    }


def _stats(records) -> dict:
    out = {"total": len(records), "PASS": 0, "FAIL": 0, "SKIP": 0}
    for rec in records:
        out[rec["result"]] = out.get(rec["result"], 0) + 1
    return out


def _md_cell(value) -> str:
    text = "" if value is None else str(value)
    return (text.replace("\r\n", "\n").replace("\r", "\n")
            .replace("|", "\\|").replace("\n", "<br>"))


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


def _describe_text(rec: dict, limit: int = 520) -> str:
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
    lines = ["| 用例 | 结果 | 引擎 | 产物 | 说明 |", "|---|---|---|---|---|"]
    for rec in records:
        label = f"{rec['id']} {rec['name']}"
        lines.append(
            "| " + " | ".join([
                _md_cell(label), rec["result"], _md_cell(_engine_text(rec)),
                _md_cell(_artifact_text(rec)), _md_cell(_describe_text(rec)),
            ]) + " |"
        )
    return lines


def write_reports(records, meta, versions, build_notes, build_skipped, sample_count) -> None:
    now = datetime.now().astimezone()
    engine_records = [r for r in records if r["section"] == "engine"]
    boundary_records = [r for r in records if r["section"] == "boundary"]
    stats_all = _stats(records)
    stats_engine = _stats(engine_records)
    stats_boundary = _stats(boundary_records)
    failures = [r for r in records if r["result"] == "FAIL"]
    skips = [r for r in records if r["result"] == "SKIP"]
    exit_code = int(meta.get("exit_code", 1))
    only = list(meta.get("only") or [])
    mode_text = "--fast（跳过重型项）" if meta.get("fast") else "完整"
    if only:
        mode_text += "；--only " + ",".join(only)

    # ---------------- JSON ----------------
    report = {
        "title": "B2+ 格式转换工具 · 验收记录",
        "generated_at": now.isoformat(timespec="seconds"),
        "root": str(ROOT),
        "samples_basic": str(BASIC_DIR),
        "samples_out": str(OUT_ROOT),
        "mode": "fast" if meta.get("fast") else "full",
        "fast": bool(meta.get("fast")),
        "only": only,
        "partial": bool(only),
        "duration_s": round(float(meta.get("duration_s", 0.0)), 2),
        "exit_code": exit_code,
        "stats": {"all": stats_all, "engine": stats_engine, "boundary": stats_boundary},
        "versions": versions,
        "sample_generation": {"count": sample_count, "notes": build_notes, "skipped": build_skipped},
        "cases": records,
        "failures": [
            {
                "id": r["id"], "name": r["name"], "error": r["error"],
                "expected_engine": r["expected_engine"], "actual_engine": r["actual_engine"],
                "target": r["target"], "details": r["details"], "notes": r["notes"],
                "jobs": r["jobs"], "logs_tail": r["logs_tail"], "error_traceback": r["error_traceback"],
            }
            for r in failures
        ],
        "skips": [{"id": r["id"], "name": r["name"], "reason": r["skip_reason"]} for r in skips],
    }
    REPORT_JSON.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")

    # ---------------- Markdown ----------------
    lines = []
    lines.append("# B2+ 格式转换工具 · 验收记录")
    lines.append("")
    lines.append(f"> 自动生成：{now.isoformat(timespec='seconds')}｜脚本：`app/tests/run_tests.py`｜模式：{mode_text}"
                 f"｜总耗时：{float(meta.get('duration_s', 0.0)):.1f}s")
    lines.append("")
    if only:
        lines.append(f"> ⚠ 本次为部分运行（--only {','.join(only)}），统计仅覆盖所选用例，不代表完整验收。")
        lines.append("")
    lines.append("## 统计")
    lines.append("")
    lines.append("| 范围 | 总数 | PASS | FAIL | SKIP |")
    lines.append("|---|---|---|---|---|")
    lines.append(f"| 引擎矩阵（26 项） | {stats_engine['total']} | {stats_engine['PASS']} | {stats_engine['FAIL']} | {stats_engine['SKIP']} |")
    lines.append(f"| 边界测试（B1–B9） | {stats_boundary['total']} | {stats_boundary['PASS']} | {stats_boundary['FAIL']} | {stats_boundary['SKIP']} |")
    lines.append(f"| **合计** | **{stats_all['total']}** | **{stats_all['PASS']}** | **{stats_all['FAIL']}** | **{stats_all['SKIP']}** |")
    lines.append("")
    lines.append(f"**退出码：{exit_code}**（有任何 FAIL → 1，否则 0；SKIP 不算失败）")
    lines.append("")
    lines.append("## 环境与工具版本")
    lines.append("")
    lines.append(f"- Python：{versions.get('python')}（{versions.get('python_implementation')}）｜执行文件：`{versions.get('executable')}`")
    lines.append(f"- 平台：{versions.get('platform')}")
    lines.append(f"- 项目根：`{ROOT}`｜样本目录：`{BASIC_DIR}`（每次重建，{sample_count} 个）｜输出根：`{OUT_ROOT}`")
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
    lines.append("## 样本生成")
    lines.append("")
    lines.append(f"- 重建 `samples/basic`：{sample_count} 个样本文件。")
    if build_notes:
        for note in build_notes:
            lines.append(f"- 备注：{note}")
    if build_skipped:
        for item in build_skipped:
            lines.append(f"- 跳过：{item}")
    if not build_notes and not build_skipped:
        lines.append("- 所有样本均已生成，无跳过。")
    lines.append("")
    lines.append("## 引擎测试矩阵（逐项）")
    lines.append("")
    lines.extend(_table_rows(engine_records))
    lines.append("")
    lines.append("## 边界测试")
    lines.append("")
    lines.extend(_table_rows(boundary_records))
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
        lines.append(f"- 期望引擎：{r.get('expected_engine') or '—'}；实际引擎：{r.get('actual_engine') or '—'}")
        lines.append(f"- 目标：{r.get('target') or '—'}；方法：{r.get('method')}；用时：{r.get('duration_s')}s")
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
        if r.get("logs_tail"):
            lines.append("- Runner/引擎日志末尾：")
            lines.append("```text")
            lines.extend(r["logs_tail"])
            lines.append("```")
        lines.append("")
    lines.append("")
    lines.append(f"*本记录由 `app/tests/run_tests.py` 自动生成；结构化数据见 `验收记录.json`。*")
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
    parser = argparse.ArgumentParser(description="B2+ 格式转换工具端到端验收测试")
    parser.add_argument("--fast", action="store_true", help="跳过重型用例（Office COM / LibreOffice / FFmpeg 转码 / B7 等）")
    parser.add_argument("--list", action="store_true", help="只列出用例，不生成样本、不运行")
    parser.add_argument("--only", default="", help="只运行指定用例（逗号分隔，如 C01,C04a,B3）；报告标记为部分运行")
    args = parser.parse_args(argv)

    all_cases = CASES + BOUNDARY
    only = [x.strip() for x in (args.only or "").split(",") if x.strip()]
    if args.list:
        print("B2+ 验收测试用例列表（* = 重型，--fast 会跳过）")
        for c in all_cases:
            print(f"  {'*' if c.heavy else ' '} {c.id:<5} [{c.section}] {c.name}")
        print(f"共 {len(all_cases)} 个用例（引擎 {len(CASES)} + 边界 {len(BOUNDARY)}）")
        return 0
    if only:
        known = {c.id for c in all_cases}
        unknown = [x for x in only if x not in known]
        if unknown:
            print(f"未知用例 id：{unknown}；用 --list 查看可用用例")
            return 2
        selected = [c for c in all_cases if c.id in only]
    else:
        selected = all_cases

    t_start = time.monotonic()
    print("=" * 72)
    print("B2+ 格式转换工具 · 端到端验收测试")
    print(f"项目根：{ROOT}")
    print(f"Python：{platform.python_version()}（{sys.executable}）")
    print(f"用例：{len(selected)} 个" +
          ("（部分运行：" + ",".join(only) + "）" if only else "") +
          ("｜--fast 跳过重型项" if args.fast else ""))
    print("=" * 72)

    try:
        samples = make_samples.build_all()
    except Exception as exc:  # noqa: BLE001
        samples = {}
        traceback.print_exc()
        make_samples.LAST_RUN.setdefault("skipped", []).append(f"make_samples 异常：{type(exc).__name__}: {exc}")
    build_notes = list(make_samples.LAST_RUN.get("notes") or [])
    build_skipped = list(make_samples.LAST_RUN.get("skipped") or [])
    print(f"样本：{len(samples)} 个" + (f"；跳过/备注 {len(build_skipped)} 项" if build_skipped else ""))

    records = []
    for case in selected:
        rec = execute_case(case, samples, args.fast)
        records.append(rec)
        line = (f"[{rec['result']}] {rec['id']:<5} {rec['name']}  引擎={rec['actual_engine'] or '—'}  "
                f"用时={rec['duration_s']}s")
        if rec["result"] == "SKIP":
            line += f"  原因={_short(rec.get('skip_reason') or '', 100)}"
        elif rec["result"] == "FAIL":
            line += f"  错误={_short(rec.get('error') or '', 200)}"
        print(line, flush=True)

    versions = collect_versions()
    stats = _stats(records)
    exit_code = 1 if stats.get("FAIL", 0) > 0 else 0
    duration = time.monotonic() - t_start
    meta = {"fast": args.fast, "only": only, "duration_s": duration, "exit_code": exit_code}
    report_error = ""
    try:
        write_reports(records, meta, versions, build_notes, build_skipped, len(samples))
    except Exception as exc:  # noqa: BLE001
        report_error = f"{type(exc).__name__}: {exc}"
        traceback.print_exc()

    print("-" * 72)
    print(f"总计 {stats['total']}：PASS {stats['PASS']}｜FAIL {stats['FAIL']}｜SKIP {stats['SKIP']}｜用时 {duration:.1f}s")
    print(f"退出码：{exit_code}")
    if report_error:
        print(f"写验收记录失败：{report_error}")
        return 1
    print(f"验收记录：{REPORT_MD}")
    print(f"结构化数据：{REPORT_JSON}")
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
