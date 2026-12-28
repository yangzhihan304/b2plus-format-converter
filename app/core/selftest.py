"""一键自检：用临时小样本逐引擎冒烟（不联网、不写用户目录）。

由状态页在后台线程调用：run_selftest(log=callable) -> list[dict]，
每项 {'engine','test','ok','detail'}。
"""
from __future__ import annotations

import shutil
import threading
import traceback
import uuid
import wave
from pathlib import Path

from core import config as config_mod
from core import registry
from core.job import Job
from engines.base import JobContext, ConversionError

TEST_TIMEOUT = 180  # 单个冒烟测试上限（秒），防止 Office 弹窗把自检挂死


def _log(log, msg: str) -> None:
    try:
        if log:
            log(msg)
    except Exception:
        pass


def _make_samples(d: Path) -> dict:
    d.mkdir(parents=True, exist_ok=True)
    paths = {}

    # --- docx ---
    docx_path = d / "自检样本.docx"
    try:
        from docx import Document
        doc = Document()
        doc.add_heading("自检标题", level=1)
        doc.add_paragraph("这是一个用于引擎自检的中文段落。")
        doc.save(str(docx_path))
        paths["docx"] = docx_path
    except Exception:
        pass

    # --- pptx ---
    try:
        from pptx import Presentation
        from pptx.util import Inches
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = "自检幻灯片"
        tb = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(6), Inches(1))
        tb.text_frame.text = "一页测试内容"
        prs.save(str(d / "自检样本.pptx"))
        paths["pptx"] = d / "自检样本.pptx"
    except Exception:
        pass

    # --- md / txt / csv / json ---
    (d / "自检.md").write_text("# 自检\n\n这是一段 **Markdown** 测试。\n", encoding="utf-8")
    paths["md"] = d / "自检.md"
    (d / "自检.txt").write_text("自检纯文本\n第二行\n", encoding="utf-8")
    paths["txt"] = d / "自检.txt"
    (d / "自检.csv").write_text("姓名,数值\n张三,12\n李四,34\n", encoding="utf-8-sig")
    paths["csv"] = d / "自检.csv"

    # --- png ---
    try:
        from PIL import Image, ImageDraw
        img = Image.new("RGB", (240, 160), (240, 245, 250))
        dr = ImageDraw.Draw(img)
        dr.rectangle((20, 20, 220, 140), outline=(30, 90, 180), width=4)
        dr.text((40, 70), "FmtConv", fill=(20, 20, 20))
        img.save(str(d / "自检图片.png"))
        paths["png"] = d / "自检图片.png"
    except Exception:
        pass

    # --- pdf ---
    try:
        import fitz
        doc = fitz.open()
        page = doc.new_page()
        page.insert_text((72, 90), "Self-test PDF page one", fontsize=16)
        page.insert_text((72, 130), "Hello FmtConv 123", fontsize=12)
        page2 = doc.new_page()
        page2.insert_text((72, 90), "Page two", fontsize=16)
        doc.save(str(d / "自检样本.pdf"))
        doc.close()
        paths["pdf"] = d / "自检样本.pdf"
    except Exception:
        pass

    # --- wav (1s 静音) ---
    try:
        wav = d / "自检静音.wav"
        with wave.open(str(wav), "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(16000)
            w.writeframes(b"\x00\x00" * 16000)
        paths["wav"] = wav
    except Exception:
        pass

    return paths


def _build_tests(samples: dict) -> list:
    """(engine_id, test_name, src_key, target, extras)"""
    tests = []
    if "docx" in samples:
        tests.append(("office_com", "docx → PDF（Word COM）", "docx", "pdf", []))
        tests.append(("libreoffice", "docx → PDF（LibreOffice）", "docx", "pdf", []))
        tests.append(("markitdown", "docx → Markdown", "docx", "md", []))
    if "md" in samples:
        tests.append(("pandoc", "Markdown → docx", "md", "docx", []))
        tests.append(("pandoc", "Markdown → PDF（Pandoc→docx→LibreOffice）", "md", "pdf", []))
    if "pdf" in samples:
        tests.append(("pymupdf", "PDF → PNG（逐页）", "pdf", "png", []))
        tests.append(("pymupdf", "PDF → 文本", "pdf", "txt", []))
    if "png" in samples:
        tests.append(("image", "PNG → JPG", "png", "jpg", []))
    if "csv" in samples:
        tests.append(("data", "CSV → JSON", "csv", "json", []))
    if "wav" in samples:
        tests.append(("ffmpeg", "WAV → MP3", "wav", "mp3", []))
    if "txt" in samples:
        tests.append(("sevenzip", "打包 ZIP", "txt", "zip", []))
    if "pptx" in samples:
        tests.append(("libreoffice", "pptx → PDF（LibreOffice）", "pptx", "pdf", []))
    return tests


def _run_one(engine_id, name, src, target, extras, root, cfg):
    registry.discover()
    eng = None
    for e in registry.all_engines():
        if e.id == engine_id:
            eng = e
            break
    if eng is None:
        return False, f"引擎未注册：{engine_id}"
    ok, reason, _ver = registry.availability(eng, refresh=True)
    if not ok:
        return False, f"不可用：{reason or '原因未知'}"
    job = Job(src=str(src), target=target, extras=[str(x) for x in extras])
    scratch = root / f"run_{uuid.uuid4().hex[:6]}"
    ctx = JobContext(job, scratch, threading.Event(), log=lambda m: None, config=cfg)
    try:
        outputs = eng.convert(job, ctx) or []
        if not outputs:
            return False, "引擎没有产出任何文件"
        for p in outputs:
            p = Path(p)
            if not p.exists():
                return False, f"产物不存在：{p.name}"
            if p.is_file() and p.stat().st_size == 0:
                return False, f"产物为空：{p.name}"
            if p.is_dir() and not any(p.rglob("*")):
                return False, f"产物目录为空：{p.name}"
        return True, f"产出 {len(outputs)} 个文件：" + "、".join(Path(p).name for p in outputs[:4])
    except ConversionError as exc:
        return False, str(exc)
    except Exception as exc:
        return False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=2)}"
    finally:
        shutil.rmtree(scratch, ignore_errors=True)


def run_selftest(log=None) -> list:
    root = config_mod.ROOT / "tmp" / ("selftest_" + uuid.uuid4().hex[:8])
    results = []
    cfg = dict(config_mod.load())
    cfg["timeout_seconds"] = min(int(cfg.get("timeout_seconds", 1800)), TEST_TIMEOUT)
    try:
        _log(log, "正在生成临时测试样本…")
        samples = _make_samples(root / "samples")
        missing = [k for k in ("docx", "md", "pdf", "png", "csv", "wav", "txt") if k not in samples]
        if missing:
            _log(log, "部分样本未能生成（缺少库？）：" + "、".join(missing))
        tests = _build_tests(samples)
        for engine_id, name, key, target, extras in tests:
            _log(log, f"自检：{name} …")
            box = {}

            def _worker(_r=box, _e=engine_id, _n=name, _s=samples[key], _t=target, _x=extras):
                try:
                    _r["result"] = _run_one(_e, _n, _s, _t, _x, root, cfg)
                except Exception as exc:  # 双保险
                    _r["result"] = (False, f"{type(exc).__name__}: {exc}")

            th = threading.Thread(target=_worker, daemon=True)
            th.start()
            th.join(TEST_TIMEOUT + 10)
            if th.is_alive():
                ok, detail = False, f"超时（>{TEST_TIMEOUT} 秒，可能被 Office 弹窗/系统提示阻塞）"
            else:
                ok, detail = box.get("result", (False, "测试线程未返回结果"))
            results.append({"engine": engine_id, "test": name, "ok": bool(ok), "detail": str(detail)})
            _log(log, ("通过" if ok else "失败") + f"：{name} — {detail}")
    finally:
        shutil.rmtree(root, ignore_errors=True)
        try:
            t = config_mod.ROOT / "tmp"
            if t.exists() and not any(t.iterdir()):
                t.rmdir()
        except OSError:
            pass
    return results
