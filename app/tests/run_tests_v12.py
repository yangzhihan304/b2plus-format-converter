# -*- coding: utf-8 -*-
"""B2+ v1.2 离线回归测试（网页/GitHub→MD 闸门与 HTML 结构、Docling 版面还原、UI 接线、复现样本）。

用法（专用 venv）：
    <venv>\\Scripts\\python.exe app\\tests\\run_tests_v12.py

不访问外网：GitHub/普通网页的联网行为由 v1.2 专项验收（2026-12-28）覆盖；
这里用本地 HTTP 夹具验证 HTML→Markdown，用本地合成文档验证 Docling。
结果写入 app/tests/验收记录_v12.md / .json；有 FAIL 时退出码 1。
"""
from __future__ import annotations

import hashlib
import http.server
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import traceback
import uuid
from datetime import datetime
from pathlib import Path

APP = Path(__file__).resolve().parent.parent
ROOT = APP.parent
sys.path.insert(0, str(APP))

RESULTS = []


def record(cid, name, ok, detail="", skipped=False):
    st = "SKIP" if skipped else ("PASS" if ok else "FAIL")
    RESULTS.append({"id": cid, "name": name, "status": st, "detail": str(detail)[:900]})
    print(f"{st:4} | {cid} | {name} | {str(detail)[:200]}", flush=True)


# ---------------- V1 registry routing ----------------
def t1():
    from core import registry
    png_md = [e.id for e in registry.engines_for("png", "md")]
    ok = "docling" not in png_md and "rapidocr" in png_md
    record("T1", "普通 png→md 链不含 docling（保持 MarkItDown/OCR 行为）", ok, f"png→md={png_md}")
    png_layout = [e.id for e in registry.engines_for("png", "layout_md")]
    docling_ok = bool(png_layout) and png_layout == ["docling"]
    record("T2", "png→layout_md 仅 docling", docling_ok, f"png→layout_md={png_layout}")
    t_pdf = registry.targets("pdf")
    t_png = registry.targets("png")
    record("T3", "支持矩阵含 layout_md", "layout_md" in t_pdf and "layout_md" in t_png, f"pdf含={'layout_md' in t_pdf}, png含={'layout_md' in t_png}")


# ---------------- V2 webmd gate ----------------
def t4():
    from core import webmd
    try:
        webmd.fetch_url_to_markdown("https://example.com", str(ROOT / "tmp" / "v12_gate"), network_allowed=False)
        record("T4", "网页→MD 默认联网闸门", False, "未抛异常")
    except Exception as exc:
        msg = str(exc)
        ok = "联网功能已关闭" in msg
        record("T4", "网页→MD 默认联网闸门", ok, f"{type(exc).__name__}: {msg[:80]}")


# ---------------- V3 webmd local HTML structure ----------------
def t5():
    from core import webmd
    html = """<!doctype html><html><head><meta charset='utf-8'><title>测试页面</title></head><body>
    <h1>主标题</h1><h2>小节</h2><ul><li>条目一</li><li>条目二</li></ul>
    <table><tr><th>名称</th><th>值</th></tr><tr><td>甲</td><td>1</td></tr></table>
    <p>正文 <a href='https://example.com/x'>链接</a></p><script>BAD_SCRIPT()</script></body></html>"""
    class H(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            body = html.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        def log_message(self, *a):
            pass
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), H)
    th = threading.Thread(target=srv.serve_forever, daemon=True)
    th.start()
    old = getattr(webmd, "_allow_private_for_test", False)
    out = ROOT / "tmp" / ("v12_webmd_" + uuid.uuid4().hex[:6])
    try:
        webmd._allow_private_for_test = True
        url = f"http://127.0.0.1:{srv.server_address[1]}/page.html"
        res = webmd.fetch_url_to_markdown(url, str(out), network_allowed=True)
        text = Path(res["path"]).read_text(encoding="utf-8")
        checks = {
            "标题": "# " in text and "主标题" in text and "小节" in text,
            "列表": ("条目一" in text and "条目二" in text),
            "表格": ("|" in text and "名称" in text and "甲" in text),
            "链接": ("https://example.com/x" in text and "链接" in text),
            "无脚本": "BAD_SCRIPT" not in text,
        }
        record("T5", "普通网页 HTML→MD 保留标题/列表/表格/链接", all(checks.values()), f"{checks}; chars={len(text)}; file={res['path']}")
    except Exception as exc:
        record("T5", "普通网页 HTML→MD 保留标题/列表/表格/链接", False, f"{type(exc).__name__}: {exc}")
    finally:
        webmd._allow_private_for_test = old
        srv.shutdown()
        shutil.rmtree(out, ignore_errors=True)


# ---------------- V4 Docling structured doc ----------------
def t6():
    try:
        import fitz
        from docx import Document
    except Exception as exc:
        record("T6", "Docling：中文文档页（标题+表格）→ 结构化 Markdown", False, f"缺少依赖：{exc}", skipped=True)
        return
    from core import registry
    from core.job import Job
    from core.runner import ConversionRunner
    docling = [e for e in registry.all_engines() if e.id == "docling"]
    if not docling or not registry.availability(docling[0], refresh=True)[0]:
        record("T6", "Docling：中文文档页（标题+表格）→ 结构化 Markdown", False, "Docling 环境不可用（设置 engine_paths.docling_python）", skipped=True)
        return
    tmp = ROOT / "tmp" / ("v12_doc_" + uuid.uuid4().hex[:6])
    tmp.mkdir(parents=True, exist_ok=True)
    try:
        doc = Document()
        doc.add_heading("格式测试报告", level=1)
        doc.add_paragraph("这是一段中文正文，用来测试版面解析是否保留标题与段落。")
        doc.add_heading("数据表格", level=2)
        table = doc.add_table(rows=4, cols=3)
        table.style = "Table Grid"
        data = [["名称", "数量", "状态"], ["苹果", "12", "正常"], ["香蕉", "8", "缺货"], ["橙子", "23", "正常"]]
        for i, row in enumerate(data):
            for j, val in enumerate(row):
                table.cell(i, j).text = val
        docx_path = tmp / "sample.docx"
        doc.save(str(docx_path))
        soffice = shutil.which("soffice.com") or r"C:\Program Files\LibreOffice\program\soffice.com"
        outdir = tmp / "pdf"; outdir.mkdir()
        prof = tmp / "lo_profile"
        rc = subprocess.run([soffice, "--headless", "--norestore", "--nologo",
                             "-env:UserInstallation=" + prof.resolve().as_uri(),
                             "--convert-to", "pdf", "--outdir", str(outdir), str(docx_path)],
                            capture_output=True, timeout=180).returncode
        pdf = outdir / "sample.pdf"
        if rc != 0 or not pdf.exists():
            record("T6", "Docling：中文文档页（标题+表格）→ 结构化 Markdown", False, f"LibreOffice 造样本失败 rc={rc}", skipped=True)
            return
        d = fitz.open(str(pdf)); pix = d[0].get_pixmap(dpi=150); png = tmp / "sample_doc.png"; pix.save(str(png)); d.close()
        job = Job(src=str(png), target="layout_md", output_dir=str(tmp / "out"))
        run = ConversionRunner(); run.start([job], "layout_md"); run.join(300)
        md = Path(job.outputs[0]).read_text(encoding="utf-8") if job.status == "success" and job.outputs else ""
        heads = sum(1 for l in md.splitlines() if l.startswith("#"))
        pipes = sum(1 for l in md.splitlines() if l.strip().startswith("|"))
        kws = sum(1 for k in ["格式测试报告", "数据表格", "苹果", "香蕉", "橙子"] if k in md)
        ok = job.status == "success" and "Docling" in job.engine and heads >= 2 and pipes >= 3 and kws >= 4
        record("T6", "Docling：中文文档页（标题+表格）→ 结构化 Markdown", ok,
               f"status={job.status}, engine={job.engine}, headings={heads}, pipe_rows={pipes}, keywords={kws}/5")
    except Exception as exc:
        record("T6", "Docling：中文文档页（标题+表格）→ 结构化 Markdown", False, f"{type(exc).__name__}: {exc}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------- V5 UI static wiring ----------------
def t7():
    try:
        import inspect
        import ui.main_window as mw
        import ui.settings_dialog as sd
        import ui.webmd_dialog as wd
        import ui.youtube_dialog as yd
        import ui.pdf_tools_dialog as pd
        scenes = getattr(mw, "_SCENES", [])
        names = [s[0] for s in scenes]
        labels = getattr(mw, "TARGET_LABELS", {})
        ok = (len(scenes) == 8 and "版面还原" in names and "OCR 识别" in names
              and labels.get("layout_md") == "版面还原（Markdown）"
              and callable(getattr(wd, "open_webmd_dialog", None))
              and callable(getattr(yd, "open_youtube_dialog", None))
              and callable(getattr(pd, "open_pdf_tools_dialog", None)))
        keys = {k for k, _ in getattr(sd, "_ENGINE_FIELDS", [])}
        need = {"ffmpeg", "ocr_python", "yt_dlp", "asr_python", "asr_script", "docling_python"}
        ok2 = need <= keys
        record("T7", "UI 接线：8 场景/版面还原标签/三个对话框工厂/设置字段", ok and ok2,
               f"scenes={names}; layout_md_label={labels.get('layout_md')}; 设置字段齐全={ok2}; 缺={sorted(need - keys)}")
    except Exception as exc:
        record("T7", "UI 接线：8 场景/版面还原标签/三个对话框工厂/设置字段", False, f"{type(exc).__name__}: {exc}")


# ---------------- V6 repro evidence ----------------
def t8():
    base = ROOT / "samples" / "issue_github_screenshot"
    files = {
        "png": base / "屏幕截图 2026-12-28 173512.png",
        "ocr_md": base / "屏幕截图 2026-12-28 173512.md",
        "docling_md": base / "baseline_docling" / "屏幕截图 2026-12-28 173512.md",
        "webmd_md": base / "baseline_webmd" / "cwyalpha-Word-Formatter-Pro.md",
    }
    missing = [k for k, v in files.items() if not v.exists()]
    if missing:
        record("T8", "复现材料与基线产物齐全（截图/OCR md/Docling 基线/网页→MD 基线）", False, f"缺少：{missing}", skipped=True)
        return
    web = files["webmd_md"].read_text(encoding="utf-8")
    doc_md = files["docling_md"].read_text(encoding="utf-8")
    checks = {
        "webmd含仓库信息表": "## 仓库信息" in web and "| Stars | 1009 |" in web,
        "webmd含README": "## README" in web,
        "webmd含文件列表": "## 文件列表" in web,
        "docling基线为线性文本(已知限制)": len(doc_md) > 1500 and not any(l.startswith("#") for l in doc_md.splitlines()) and not any(l.strip().startswith("|") for l in doc_md.splitlines()),
    }
    record("T8", "复现材料与基线产物齐全（截图/OCR md/Docling 基线/网页→MD 基线）", all(checks.values()), f"{checks}; web_chars={len(web)}; doc_chars={len(doc_md)}")


# ---------------- V7 legacy .doc -> md ----------------
def t9():
    name = "注册表：老式 .doc→md 由复合引擎声明（MarkItDown 不再假声明）"
    try:
        from core import registry
        markitdown = next((e for e in registry.all_engines() if e.id == "markitdown"), None)
        chain = [e.id for e in registry.engines_for("doc", "md", refresh=True)]
        tgt = registry.targets("doc", refresh=True)
        png_md = [e.id for e in registry.engines_for("png", "md")]
        docx_md = [e.id for e in registry.engines_for("docx", "md")]
        checks = {
            "targets含md": "md" in tgt,
            "链为doc2md": chain == ["doc2md"],
            "markitdown不再声明doc": markitdown is not None and not markitdown.supports("doc", "md"),
            "markitdown仍支持docx": markitdown is not None and markitdown.supports("docx", "md"),
            "png→md不变": png_md[:1] == ["markitdown"] and "rapidocr" in png_md,
            "docx→md不变": docx_md == ["markitdown"],
        }
        record("T9", name, all(checks.values()), f"{checks}; doc targets={tgt}; doc→md={chain}")
    except Exception as exc:
        record("T9", name, False, f"{type(exc).__name__}: {exc}")


def t10():
    name = "老式 .doc→md：合成 .doc 经真实 Runner 成功且输出含预期文字"
    from core import config as config_mod
    from core import registry, logging_setup
    from core.job import Job
    from core.runner import ConversionRunner
    import engines.libreoffice as lo_mod

    tmp = ROOT / "tmp" / ("v12_docmd_" + uuid.uuid4().hex[:6])
    tmp.mkdir(parents=True, exist_ok=True)
    real_cfg_path = ROOT / "config.json"
    cfg_before = real_cfg_path.read_bytes() if real_cfg_path.exists() else None
    orig = {
        "root": config_mod.ROOT,
        "cfg": config_mod.CONFIG_PATH,
        "cache": config_mod._cache,
        "log_dir": getattr(logging_setup, "LOG_DIR", None),
        "log_file": getattr(logging_setup, "LOG_FILE", None),
        "app_root": lo_mod.app_root,
    }
    try:
        try:
            from docx import Document
        except Exception as exc:
            record("T10", name, False, f"缺少 python-docx：{exc}", skipped=True)
            return
        soffice = shutil.which("soffice.com") or r"C:\Program Files\LibreOffice\program\soffice.com"
        if not soffice or not Path(soffice).exists():
            record("T10", name, False, "未找到 LibreOffice（soffice.com），无法生成合成 .doc 夹具", skipped=True)
            return

        # 合成 docx → LibreOffice 转成真正的 Word 97-2003 二进制 .doc（不使用任何用户文件）
        doc = Document()
        doc.add_heading("老式 Word 文档回归样张", level=1)
        doc.add_paragraph("这是一份合成的 Word 97-2003 二进制 .doc 夹具，用于验证老式 .doc 自动转 Markdown。")
        doc.add_paragraph("关键句：选课指南与课程说明应完整保留。")
        doc.add_heading("要点", level=2)
        doc.add_paragraph("第一条：老式 .doc 无需手动先转 docx。")
        doc.add_paragraph("第二条：输出为 Markdown。")
        docx_fixture = tmp / "legacy_fixture.docx"
        doc.save(str(docx_fixture))
        fix_out = tmp / "fixture_out"
        fix_out.mkdir()
        rc = subprocess.run(
            [soffice, "--headless", "--norestore", "--nologo",
             "-env:UserInstallation=" + (tmp / "lo_prof").resolve().as_uri(),
             "--convert-to", "doc:MS Word 97", "--outdir", str(fix_out), str(docx_fixture)],
            capture_output=True, timeout=180,
        ).returncode
        doc_fixture = fix_out / "legacy_fixture.doc"
        if rc != 0 or not doc_fixture.exists() or doc_fixture.stat().st_size == 0:
            record("T10", name, False, f"合成 .doc 夹具生成失败 rc={rc} exists={doc_fixture.exists()}", skipped=True)
            return
        head = doc_fixture.read_bytes()[:8].hex().upper()
        if head != "D0CF11E0A1B11AE1":
            record("T10", name, False, f"合成夹具不是 OLE2 .doc（头={head}）")
            return

        # 把配置/日志/临时根/LO profile 全部重定向到临时目录，不触碰真实 config/queue_state/logs/lo_profile
        fake_root = tmp / "project_root"
        fake_root.mkdir()
        config_mod.ROOT = fake_root
        config_mod.CONFIG_PATH = tmp / "config.json"
        config_mod._cache = None
        logging_setup.LOG_DIR = tmp / "logs"
        logging_setup.LOG_FILE = tmp / "logs" / "app.log"
        lo_mod.app_root = lambda: tmp

        out_dir = tmp / "out"
        job = Job(src=str(doc_fixture), target="md", output_dir=str(out_dir))
        logs = []
        run = ConversionRunner(log_fn=lambda level, msg: logs.append(f"{level}:{msg}"))
        run.start([job], "md")
        run.join(240)
        md = Path(job.outputs[0]).read_text(encoding="utf-8") if job.status == "success" and job.outputs else ""
        kws = ["老式 Word 文档回归样张", "合成的 Word 97-2003 二进制", "选课指南与课程说明应完整保留", "第一条", "第二条"]
        hit = [k for k in kws if k in md]
        leftovers = [p.name for p in out_dir.iterdir() if p.suffix.lower() == ".docx"] if out_dir.exists() else []
        scratch_root = fake_root / "tmp"
        leftover_docx_in_scratch = list(scratch_root.rglob("*.docx")) if scratch_root.exists() else []
        cfg_after = real_cfg_path.read_bytes() if real_cfg_path.exists() else None
        checks = {
            "status=success": job.status == "success",
            "engine=复合": job.engine == "LibreOffice + MarkItDown",
            "关键字齐全": len(hit) == len(kws),
            "md非空": len(md.strip()) > 0,
            "输出无docx": not leftovers,
            "scratch已清理": not leftover_docx_in_scratch and (not scratch_root.exists() or not any(scratch_root.iterdir())),
            "真实config未改": cfg_before == cfg_after,
        }
        record("T10", name, all(checks.values()),
               f"status={job.status}; engine={job.engine}; chars={len(md)}; keywords={len(hit)}/{len(kws)}; "
               f"checks={checks}; msg={job.message[:100]}; log={logs[-1][:140] if logs else ''}")
    except Exception as exc:
        record("T10", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=2)}")
    finally:
        config_mod.ROOT = orig["root"]
        config_mod.CONFIG_PATH = orig["cfg"]
        config_mod._cache = orig["cache"]
        if orig["log_dir"] is not None:
            logging_setup.LOG_DIR = orig["log_dir"]
        if orig["log_file"] is not None:
            logging_setup.LOG_FILE = orig["log_file"]
        lo_mod.app_root = orig["app_root"]
        try:
            registry.invalidate()
        except Exception:
            pass
        shutil.rmtree(tmp, ignore_errors=True)


def t11():
    name = "老式 .doc→md：LibreOffice/MarkItDown 缺失时返回可操作中文错误"
    import engines.libreoffice as lo_mod
    import engines.doc_md_engine as dm
    from core.job import Job
    orig_lo_find = lo_mod._find_soffice
    orig_dm_find = dm._find_soffice
    orig_md_cls = dm.MarkItDownEngine
    tmp = ROOT / "tmp" / ("v12_docmd_err_" + uuid.uuid4().hex[:6])
    tmp.mkdir(parents=True, exist_ok=True)
    dummy = tmp / "dummy.doc"
    dummy.write_bytes(b"not-a-real-doc")
    try:
        class _Ctx:
            def check_cancel(self):
                pass
            def log(self, message):
                pass
            def progress(self, value):
                pass

        lo_mod._find_soffice = lambda: None
        dm._find_soffice = lambda: None
        ok_lo, msg_lo, _ = dm.DocToMarkdownEngine().available()
        conv_msg = ""
        try:
            dm.DocToMarkdownEngine().convert(Job(src=str(dummy), target="md"), _Ctx())
        except Exception as exc:
            conv_msg = str(exc)

        # 先恢复 LibreOffice 补丁，再单独验证 MarkItDown 缺失分支
        lo_mod._find_soffice = orig_lo_find
        dm._find_soffice = orig_dm_find

        class _NoMD:
            def available(self):
                return False, "未安装或无法导入 MarkItDown（模拟）。", ""

        dm.MarkItDownEngine = _NoMD
        ok_md, msg_md, _ = dm.DocToMarkdownEngine().available()
        checks = {
            "soffice缺失不可用": ok_lo is False,
            "soffice提示可操作": ("LibreOffice" in msg_lo and "设置" in msg_lo and "soffice" in msg_lo),
            "convert提示可操作": ("LibreOffice" in conv_msg and "设置" in conv_msg and "soffice" in conv_msg),
            "MarkItDown缺失不可用": ok_md is False,
            "MarkItDown提示可操作": ("MarkItDown" in msg_md and ("安装" in msg_md or "设置" in msg_md)),
        }
        record("T11", name, all(checks.values()),
               f"{checks}; lo={msg_lo[:110]}; md={msg_md[:110]}; conv={conv_msg[:110]}")
    except Exception as exc:
        record("T11", name, False, f"{type(exc).__name__}: {exc}")
    finally:
        lo_mod._find_soffice = orig_lo_find
        dm._find_soffice = orig_dm_find
        dm.MarkItDownEngine = orig_md_cls
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------- 历史记录（v1.2 新增）----------------
_REAL_STATE_FILES = ("config.json", "queue_state.json", "output_history.json")


def _snapshot_real_state():
    out = {}
    for name in _REAL_STATE_FILES:
        p = ROOT / name
        out[name] = p.read_bytes() if p.exists() else None
    return out


def _real_state_changed(before):
    changed = []
    for name, data in before.items():
        p = ROOT / name
        now = p.read_bytes() if p.exists() else None
        if now != data:
            changed.append(name)
    return changed


def _restore_real_state(before):
    for name, data in before.items():
        p = ROOT / name
        try:
            if data is None:
                if p.exists():
                    p.unlink()
            else:
                p.write_bytes(data)
        except OSError:
            pass


def t12():
    name = "历史记录纯逻辑：追加/读取往返、上限50、损坏容错、原子写、多输出目录去重"
    from ui import _history_helpers as hh

    tmp = ROOT / "tmp" / ("v12_history_logic_" + uuid.uuid4().hex[:6])
    tmp.mkdir(parents=True, exist_ok=True)
    try:
        p = tmp / "output_history.json"
        empty_missing = hh.load_history(p, warn=lambda m: None) == []

        class J:
            def __init__(self, src, status, outputs=None, output_dir=""):
                self.src = src
                self.status = status
                self.outputs = list(outputs or [])
                self.output_dir = output_dir
                self.name = Path(src).name

        out1 = tmp / "out1"; out1.mkdir()
        out2 = tmp / "out2"; out2.mkdir()
        f1 = out1 / "a.pdf"; f1.write_bytes(b"x")
        f2 = out2 / "b.pdf"; f2.write_bytes(b"x")
        f3 = out1 / "c.pdf"; f3.write_bytes(b"x")
        jobs = [
            J(str(tmp / "a.docx"), "success", [str(f1), str(f2), str(f3)]),
            J(str(tmp / "b.docx"), "success", [], str(out2)),
            J(str(tmp / "c.docx"), "failed"),
            J(str(tmp / "d.docx"), "cancelled"),
            J(str(tmp / "e.docx"), "skipped"),
        ]
        e = hh.build_history_entry(jobs, target="pdf", target_label="PDF", fallback_dirs=[str(out1)])
        counts_ok = (e["total"], e["success"], e["failed"], e["cancelled"], e["skipped"]) == (5, 2, 1, 1, 1)
        dirs_ok = e["output_dirs"] == [str(out1), str(out2)]
        tz_ok = bool(datetime.fromisoformat(e["time"]).tzinfo)
        summary_ok = "a.docx" in e["summary"] and "5" in e["summary"]
        label_ok = e["target"] == "pdf" and e["target_label"] == "PDF"

        hh.append_history(p, e, warn=lambda m: None)
        loaded = hh.load_history(p, warn=lambda m: None)
        roundtrip = (
            len(loaded) == 1
            and loaded[0]["time"] == e["time"]
            and loaded[0]["output_dirs"] == [str(out1), str(out2)]
            and loaded[0]["success"] == 2
            and loaded[0]["id"] == e["id"]
        )
        tmp_residue_1 = [x.name for x in tmp.iterdir() if x.name.endswith(".tmp")]

        for i in range(58):
            hh.append_history(
                p,
                {"time": f"2026-12-31T20:00:{i % 60:02d}+08:00", "target": "pdf", "target_label": "PDF",
                 "total": 1, "success": 1, "output_dirs": [str(out1)], "summary": f"n{i}"},
                warn=lambda m: None,
            )
        loaded50 = hh.load_history(p, warn=lambda m: None)
        limit_ok = (
            len(loaded50) == 50
            and hh.MAX_HISTORY == 50
            and loaded50[0]["summary"] == "n57"
            and loaded50[-1]["summary"] == "n8"
        )
        tmp_residue_2 = [x.name for x in tmp.iterdir() if x.name.endswith(".tmp")]

        warns = []
        p.write_text("{not valid json", encoding="utf-8")
        corrupt = hh.load_history(p, warn=warns.append) == [] and len(warns) == 1 and "损坏" in warns[0]
        warns2 = []
        p.write_text('{"time": "2026-12-31T20:00:00+08:00"}', encoding="utf-8")
        wrong = hh.load_history(p, warn=warns2.append) == [] and len(warns2) == 1 and "结构不正确" in warns2[0]
        rec_warns = []
        recovered = len(hh.append_history(p, e, warn=rec_warns.append)) == 1 and len(hh.load_history(p, warn=lambda m: None)) == 1

        # 条目级容错：坏条目跳过，好条目保留并告警
        warns3 = []
        p.write_text(json.dumps([{"no_time": 1}, {"time": "2026-12-31T20:00:00+08:00", "output_dirs": [str(out1), str(out1)]}], ensure_ascii=False), encoding="utf-8")
        partial = hh.load_history(p, warn=warns3.append)
        partial_ok = len(partial) == 1 and partial[0]["output_dirs"] == [str(out1)] and len(warns3) == 1 and "跳过" in warns3[0]

        hh.clear_history(p)
        cleared = hh.load_history(p, warn=lambda m: None) == [] and not p.exists()
        hh.clear_history(p)  # 再清一次不抛

        # 全失败/取消：退回 job.output_dir，再退回 _last_opened_dir / 输出目录输入框
        ef = hh.build_history_entry([J(str(tmp / "x.docx"), "failed", [], str(out2))], target="pdf", fallback_dirs=[str(tmp / "fb")])
        fb1_ok = ef["output_dirs"] == [str(out2)]
        ef2 = hh.build_history_entry([J(str(tmp / "x.docx"), "cancelled")], target="pdf", fallback_dirs=[str(tmp / "fb1"), str(tmp / "fb2")])
        fb2_ok = ef2["output_dirs"] == [str(tmp / "fb1")]
        ef3 = hh.build_history_entry([], target="", fallback_dirs=[])
        fb3_ok = ef3["output_dirs"] == [] and ef3["total"] == 0

        checks = {
            "文件不存在返回空": empty_missing,
            "计数正确": counts_ok,
            "多输出目录去重保序": dirs_ok,
            "时间为带时区ISO": tz_ok,
            "摘要与目标": summary_ok and label_ok,
            "追加/读取往返": roundtrip,
            "原子写无tmp残留": not tmp_residue_1 and not tmp_residue_2,
            "上限50截断(新在前)": limit_ok,
            "损坏JSON按空并WARN": corrupt,
            "顶层结构不对按空并WARN": wrong,
            "损坏后追加可恢复": recovered,
            "坏条目跳过好条目保留": partial_ok,
            "清空后为空": cleared,
            "兜底目录job.output_dir": fb1_ok,
            "兜底_last_opened_dir/out_dir": fb2_ok,
            "空任务不崩": fb3_ok,
        }
        record("T12", name, all(checks.values()), f"{checks}; residue={tmp_residue_1 + tmp_residue_2}")
    except Exception as exc:
        record("T12", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


class _HistoryFakeRunner:
    """测试用 Runner 替身：不改线程、不做真实转换，只提供 _finalize_run 需要的快照接口。"""

    def __init__(self, jobs, cancelled=False):
        self.jobs = list(jobs)
        self.cancelled = bool(cancelled)

    def is_busy(self):
        return False

    def snapshot(self):
        return (len(self.jobs), len(self.jobs), "", False)

    @property
    def overall(self):
        return 1.0


def t13():
    name = "主窗口：任务结束(成功/失败/取消)写 output_history.json，清空队列后历史仍在，历史入口可用"
    import tkinter as tk
    import ui.main_window as mw
    from core import config as config_mod
    from core import logging_setup
    from core.job import Job, SUCCESS, FAILED, CANCELLED
    from ui._history_helpers import load_history, history_path

    tmp = ROOT / "tmp" / ("v12_history_ui_" + uuid.uuid4().hex[:6])
    fake_root = tmp / "project_root"
    fake_root.mkdir(parents=True)
    real_before = _snapshot_real_state()
    orig = {
        "root": config_mod.ROOT,
        "cfg": config_mod.CONFIG_PATH,
        "cache": config_mod._cache,
        "log_dir": logging_setup.LOG_DIR,
        "log_file": logging_setup.LOG_FILE,
        "write": logging_setup.write,
        "showinfo": mw.messagebox.showinfo,
        "showwarning": mw.messagebox.showwarning,
        "showerror": mw.messagebox.showerror,
    }
    app = None
    try:
        config_mod.ROOT = fake_root
        config_mod.CONFIG_PATH = tmp / "config.json"
        config_mod._cache = None
        logging_setup.LOG_DIR = tmp / "logs"
        logging_setup.LOG_FILE = tmp / "logs" / "app.log"
        log_lines = []
        logging_setup.write = lambda level, msg: log_lines.append(f"{level}:{msg}")
        boxes = []
        mw.messagebox.showinfo = lambda *a, **k: boxes.append(("info", a)) or "ok"
        mw.messagebox.showwarning = lambda *a, **k: boxes.append(("warning", a)) or "ok"
        mw.messagebox.showerror = lambda *a, **k: boxes.append(("error", a)) or "ok"
        try:
            app = mw.MainWindow()
        except tk.TclError as exc:
            record("T13", name, False, f"无 Tk 环境：{exc}", skipped=True)
            return
        app.withdraw()
        app.update_idletasks()

        out_dir = tmp / "out"; out_dir.mkdir()
        fallback_dir = tmp / "fallback_out"; fallback_dir.mkdir()
        srcs = []
        for n in ("a.docx", "b.docx", "c.docx"):
            s = tmp / n
            s.write_bytes(b"x")
            srcs.append(str(s))

        ok_job = Job(src=srcs[0], target="pdf", output_dir=str(out_dir), status=SUCCESS,
                     outputs=[str(out_dir / "a.pdf")], engine="fake")
        bad_job = Job(src=srcs[1], target="pdf", output_dir=str(out_dir), status=FAILED, message="模拟失败")
        cancel_job = Job(src=srcs[2], target="pdf", output_dir="", status=CANCELLED)
        for j in (ok_job, bad_job, cancel_job):
            app.queue_model.add_job(j)
        app._target = "pdf"
        app._runner = _HistoryFakeRunner([ok_job, bad_job, cancel_job], cancelled=True)
        app._busy = True
        app._finalize_run()

        hist_file = history_path(fake_root)
        entries = load_history(hist_file, warn=lambda m: None)
        first = entries[0] if entries else {}
        rec_ok = (
            len(entries) == 1
            and first.get("target") == "pdf"
            and first.get("target_label") == "PDF"
            and (first.get("total"), first.get("success"), first.get("failed"), first.get("cancelled"), first.get("skipped")) == (3, 1, 1, 1, 0)
            and first.get("output_dirs") == [str(out_dir)]
            and "a.docx" in first.get("summary", "")
            and bool(datetime.fromisoformat(first.get("time", "")).tzinfo)
        )
        cfg_redirected = bool((tmp / "config.json").exists()) and config_mod.CONFIG_PATH == tmp / "config.json"
        queue_after_run = (fake_root / "queue_state.json").exists()

        # 清空队列：历史仍在，未完成队列状态照旧删除
        app._clear_queue()
        hist_after_clear = load_history(hist_file, warn=lambda m: None)
        queue_deleted = not (fake_root / "queue_state.json").exists()
        clear_ok = len(hist_after_clear) == 1 and hist_after_clear[0].get("time") == first.get("time") and queue_deleted

        # 第二次：全部失败/取消（无成功）也写
        app._last_opened_dir = str(out_dir)
        fail2 = Job(src=srcs[0], target="pdf", output_dir=str(out_dir), status=FAILED, message="模拟失败2")
        cancel2 = Job(src=srcs[1], target="pdf", output_dir="", status=CANCELLED)
        for j in (fail2, cancel2):
            app.queue_model.add_job(j)
        app._runner = _HistoryFakeRunner([fail2, cancel2], cancelled=True)
        app._busy = True
        app._finalize_run()
        entries2 = load_history(hist_file, warn=lambda m: None)
        second = entries2[0] if entries2 else {}
        fail_ok = (
            len(entries2) == 2
            and (second.get("total"), second.get("success"), second.get("failed"), second.get("cancelled")) == (2, 0, 1, 1)
            and second.get("output_dirs") == [str(out_dir)]
            and entries2[-1].get("time") == first.get("time")
        )

        # 第三次：job.output_dir 为空时退回上次输出目录 / 输出目录输入框
        app._clear_queue()
        app._last_opened_dir = ""
        app.out_dir_var.set(str(fallback_dir))
        fail3 = Job(src=srcs[2], target="pdf", output_dir="", status=FAILED, message="模拟失败3")
        app.queue_model.add_job(fail3)
        app._runner = _HistoryFakeRunner([fail3], cancelled=False)
        app._busy = True
        app._finalize_run()
        entries3 = load_history(hist_file, warn=lambda m: None)
        third = entries3[0] if entries3 else {}
        fallback_ok = len(entries3) == 3 and third.get("output_dirs") == [str(fallback_dir)] and third.get("target") == "pdf"
        app._clear_queue()
        still3 = len(load_history(hist_file, warn=lambda m: None)) == 3

        # 历史入口：打开（非模态）→ 再点复用 → 关闭后再点重新读取文件并刷新
        app._open_history()
        dlg1 = app._history_dialog
        opened_ok = dlg1 is not None and len(dlg1.tree.get_children()) == 3
        app._open_history()
        reused_ok = app._history_dialog is dlg1
        if dlg1 is not None:
            dlg1.close()
        app._open_history()
        dlg2 = app._history_dialog
        reopened_ok = dlg2 is not None and dlg2 is not dlg1 and len(dlg2.tree.get_children()) == 3
        if dlg2 is not None:
            dlg2.close()

        changed = _real_state_changed(real_before)
        checks = {
            "任务结束写入历史(计数/目录/目标/摘要/时区)": rec_ok,
            "config重定向到临时目录": cfg_redirected,
            "失败/取消任务保留queue_state(原逻辑)": queue_after_run,
            "清空队列后历史仍在": clear_ok,
            "全失败/取消也记录": fail_ok,
            "无job.output_dir时兜底out_dir输入框": fallback_ok,
            "清空队列不影响历史条数": still3,
            "历史入口打开并列出": opened_ok,
            "重复点击复用同一窗口": reused_ok,
            "关闭后再开刷新": reopened_ok,
            "真实config/queue_state/output_history未被触碰": not changed,
        }
        record("T13", name, all(checks.values()),
               f"{checks}; entries={len(entries3)}; changed={changed}; boxes={len(boxes)}; logs={len(log_lines)}")
    except Exception as exc:
        record("T13", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        config_mod.ROOT = orig["root"]
        config_mod.CONFIG_PATH = orig["cfg"]
        config_mod._cache = orig["cache"]
        logging_setup.LOG_DIR = orig["log_dir"]
        logging_setup.LOG_FILE = orig["log_file"]
        logging_setup.write = orig["write"]
        mw.messagebox.showinfo = orig["showinfo"]
        mw.messagebox.showwarning = orig["showwarning"]
        mw.messagebox.showerror = orig["showerror"]
        if _real_state_changed(real_before):
            _restore_real_state(real_before)
        shutil.rmtree(tmp, ignore_errors=True)


def t14():
    name = "历史窗口：列出记录、打开文件夹、复制路径、多目录选择、缺失目录提示、清空确认、重开刷新"
    import tkinter as tk
    import ui.history_dialog as hd
    from ui._history_helpers import append_history, load_history

    tmp = ROOT / "tmp" / ("v12_history_dlg_" + uuid.uuid4().hex[:6])
    tmp.mkdir(parents=True, exist_ok=True)
    hist = tmp / "output_history.json"
    dir_a = tmp / "dirA"; dir_a.mkdir()
    dir_b = tmp / "dirB"; dir_b.mkdir()
    missing = tmp / "missing_dir"
    real_before = _snapshot_real_state()
    orig_startfile = getattr(os, "startfile", None)
    had_startfile = hasattr(os, "startfile")
    orig_ask = hd.messagebox.askyesno
    orig_info = hd.messagebox.showinfo
    orig_warn = hd.messagebox.showwarning
    orig_err = hd.messagebox.showerror
    root = None
    dlgs = []
    try:
        e_multi = {"time": "2026-12-31T20:00:00+08:00", "target": "pdf", "target_label": "PDF",
                   "total": 3, "success": 2, "failed": 1, "cancelled": 0, "skipped": 0,
                   "output_dirs": [str(dir_a), str(dir_b), str(dir_b)], "summary": "a.docx 等 3 个文件"}
        e_single = {"time": "2026-12-31T19:00:00+08:00", "target": "md", "target_label": "Markdown",
                    "total": 1, "success": 1, "failed": 0, "output_dirs": [str(dir_a)], "summary": "b.docx"}
        e_missing = {"time": "2026-12-30T18:00:00+08:00", "target": "png", "target_label": "",
                     "total": 1, "success": 0, "failed": 1, "cancelled": 1, "skipped": 1,
                     "output_dirs": [str(missing)], "summary": "c.docx"}
        e_nodir = {"time": "2026-12-29T18:00:00+08:00", "target": "pdf", "total": 0, "output_dirs": [], "summary": ""}
        for e in (e_nodir, e_missing, e_single, e_multi):
            append_history(hist, e, warn=lambda m: None)

        started = []
        boxes = {"info": [], "warning": [], "error": [], "ask": []}
        ask_answer = {"v": True}
        os.startfile = lambda p: started.append(p)
        hd.messagebox.showinfo = lambda *a, **k: boxes["info"].append(a) or "ok"
        hd.messagebox.showwarning = lambda *a, **k: boxes["warning"].append(a) or "ok"
        hd.messagebox.showerror = lambda *a, **k: boxes["error"].append(a) or "ok"
        hd.messagebox.askyesno = lambda *a, **k: (boxes["ask"].append(a), ask_answer["v"])[1]

        root = tk.Tk()
        root.withdraw()
        warns = []
        dlg = hd.HistoryDialog(root, log_cb=lambda lvl, msg: warns.append(f"{lvl}:{msg}"), path=hist)
        dlgs.append(dlg)
        dlg.update_idletasks()

        rows = dlg.tree.get_children()
        rows_ok = len(rows) == 4 and len(dlg.entries) == 4
        v0 = dlg.tree.item("h0", "values") if len(rows) == 4 else ()
        v2 = dlg.tree.item("h2", "values") if len(rows) == 4 else ()
        display_ok = (
            len(v0) == 4
            and "2026-12-31" in str(v0[0])
            and str(v0[1]) == "PDF"
            and "成功 2" in str(v0[2]) and "失败 1" in str(v0[2])
            and "等 2 个文件夹" in str(v0[3])
            and "dirA" in str(v0[3])
            and str(v2[1]) == "PNG" and "取消 1" in str(v2[2]) and "跳过 1" in str(v2[2])
        )
        detail_ok = False
        try:
            dlg.tree.selection_set("h0")
            dlg.update_idletasks()
            dlg._on_select()
            detail = dlg.detail_var.get()
            detail_ok = str(dir_a) in detail and str(dir_b) in detail and "a.docx" in detail
        except tk.TclError:
            pass

        started.clear()
        dlg.tree.selection_set("h1")
        dlg.update_idletasks()
        single_ok = dlg.open_selected() is True and started == [str(dir_a)] and not boxes["warning"]

        copied = []
        dlg._write_clipboard = copied.append
        copy_single_ok = dlg.copy_selected() is True and copied and copied[-1] == str(dir_a)

        dlg.tree.selection_set("h0")
        dlg.update_idletasks()
        choose_calls = []
        dlg._choose_dir = lambda dirs: (choose_calls.append(list(dirs)), str(dir_b))[1]
        multi_ok = (
            dlg.open_selected() is True
            and choose_calls and choose_calls[-1] == [str(dir_a), str(dir_b)]
            and started[-1] == str(dir_b)
        )
        copy_multi_ok = dlg.copy_selected() is True and copied and copied[-1] == str(dir_a) + "\n" + str(dir_b)

        n_started = len(started)
        dlg._choose_dir = lambda dirs: None
        choose_cancel_ok = dlg.open_selected() is False and len(started) == n_started and len(boxes["warning"]) == 0
        dlg._choose_dir = lambda dirs: str(dir_a)

        dlg.tree.selection_set("h2")
        dlg.update_idletasks()
        n_started = len(started)
        missing_ok = (
            dlg.open_selected() is False
            and len(started) == n_started
            and len(boxes["warning"]) == 1
            and "文件夹不存在" in boxes["warning"][-1][0]
            and str(missing) in boxes["warning"][-1][1]
        )

        def _boom(_p):
            raise OSError("模拟打开失败")

        os.startfile = _boom
        dlg.tree.selection_set("h1")
        dlg.update_idletasks()
        startfile_error_ok = (
            dlg.open_selected() is False
            and len(boxes["error"]) == 1
            and "无法打开" in boxes["error"][-1][0]
        )
        os.startfile = lambda p: started.append(p)

        dlg.tree.selection_set("h3")
        dlg.update_idletasks()
        n_info = len(boxes["info"])
        nodir_ok = (
            dlg.open_selected() is False
            and dlg.copy_selected() is False
            and len(boxes["info"]) == n_info + 2
        )

        ask_answer["v"] = False
        clear_declined_ok = dlg.clear_all() is False and len(dlg.entries) == 4 and hist.exists() and len(boxes["ask"]) == 1
        ask_answer["v"] = True
        clear_ok = (
            dlg.clear_all() is True
            and dlg.tree.get_children() == ()
            and dlg.entries == []
            and not hist.exists()
            and len(boxes["ask"]) == 2
        )

        dlg.close()
        dlg2 = hd.HistoryDialog(root, log_cb=lambda lvl, msg: None, path=hist)
        dlgs.append(dlg2)
        dlg2.update_idletasks()
        empty_after_clear = dlg2.tree.get_children() == ()
        append_history(hist, e_single, warn=lambda m: None)
        dlg2.refresh()
        refresh_ok = len(dlg2.tree.get_children()) == 1
        dlg2.close()
        dlg3 = hd.HistoryDialog(root, log_cb=lambda lvl, msg: None, path=hist)
        dlgs.append(dlg3)
        dlg3.update_idletasks()
        reopen_ok = len(dlg3.tree.get_children()) == 1
        dlg3.close()

        hist.write_text("{bad json", encoding="utf-8")
        warns2 = []
        dlg4 = hd.HistoryDialog(root, log_cb=lambda lvl, msg: warns2.append(f"{lvl}:{msg}"), path=hist)
        dlgs.append(dlg4)
        dlg4.update_idletasks()
        corrupt_ok = dlg4.tree.get_children() == () and bool(warns2) and warns2[0].startswith("WARN") and "损坏" in warns2[0]
        dlg4.close()

        changed = _real_state_changed(real_before)
        checks = {
            "列出4条记录": rows_ok,
            "列显示时间/目标/成功失败/目录截断": display_ok,
            "选中显示完整路径": detail_ok,
            "打开单目录调用startfile": single_ok,
            "复制单目录路径": copy_single_ok,
            "多目录先选择再打开": multi_ok,
            "复制多目录全部路径": copy_multi_ok,
            "多目录取消不打开": choose_cancel_ok,
            "目录不存在中文提示不崩": missing_ok,
            "startfile异常中文提示不崩": startfile_error_ok,
            "无目录记录提示不崩": nodir_ok,
            "清空历史先确认(取消则保留)": clear_declined_ok,
            "确认后清空文件与列表": clear_ok,
            "清空后重开为空": empty_after_clear,
            "refresh重新读取": refresh_ok,
            "关闭后再开重新读取文件": reopen_ok,
            "损坏历史按空并WARN": corrupt_ok,
            "真实config/queue_state/output_history未被触碰": not changed,
        }
        record("T14", name, all(checks.values()), f"{checks}; copied={ [c[:60] for c in copied] }; changed={changed}")
    except Exception as exc:
        record("T14", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        for d in dlgs:
            try:
                d.destroy()
            except Exception:
                pass
        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass
        if had_startfile:
            os.startfile = orig_startfile
        else:
            try:
                del os.startfile
            except AttributeError:
                pass
        hd.messagebox.askyesno = orig_ask
        hd.messagebox.showinfo = orig_info
        hd.messagebox.showwarning = orig_warn
        hd.messagebox.showerror = orig_err
        if _real_state_changed(real_before):
            _restore_real_state(real_before)
        shutil.rmtree(tmp, ignore_errors=True)


def t15():
    name = "主窗口 940×620：8 场景按钮与 3 工具按钮行内不溢出，历史按钮在操作行内可见"
    import tkinter as tk
    from tkinter import ttk
    import ui.main_window as mw
    from core import config as config_mod
    from core import logging_setup

    tmp = ROOT / "tmp" / ("v12_history_layout_" + uuid.uuid4().hex[:6])
    fake_root = tmp / "project_root"
    fake_root.mkdir(parents=True)
    real_before = _snapshot_real_state()
    orig = {
        "root": config_mod.ROOT, "cfg": config_mod.CONFIG_PATH, "cache": config_mod._cache,
        "log_dir": logging_setup.LOG_DIR, "log_file": logging_setup.LOG_FILE,
        "write": logging_setup.write,
        "showinfo": mw.messagebox.showinfo, "showwarning": mw.messagebox.showwarning,
        "showerror": mw.messagebox.showerror,
    }
    app = None
    try:
        config_mod.ROOT = fake_root
        config_mod.CONFIG_PATH = tmp / "config.json"
        config_mod._cache = None
        logging_setup.LOG_DIR = tmp / "logs"
        logging_setup.LOG_FILE = tmp / "logs" / "app.log"
        logging_setup.write = lambda level, msg: None
        mw.messagebox.showinfo = lambda *a, **k: "ok"
        mw.messagebox.showwarning = lambda *a, **k: "ok"
        mw.messagebox.showerror = lambda *a, **k: "ok"
        try:
            app = mw.MainWindow()
        except tk.TclError as exc:
            record("T15", name, False, f"无 Tk 环境：{exc}", skipped=True)
            return
        app.geometry("940x620")
        app.deiconify()
        for _ in range(3):
            app.update_idletasks()
            app.update()

        win_w = app.winfo_width()
        win_h = app.winfo_height()
        scenes = app._scenario_buttons
        tools = app._tool_buttons
        sf = app._scene_frame
        ff = app._files_frame
        tf = app._top_frame
        af = app._actions_frame
        scene_fit = (
            len(scenes) == 8
            and all(b.winfo_ismapped() and b.winfo_x() + b.winfo_width() <= sf.winfo_width() + 1 for b in scenes)
            and sf.winfo_x() + sf.winfo_width() <= tf.winfo_width() + 1
        )
        left_btns = [app._btn_add_files, app._btn_add_folder, app._btn_remove, app._btn_clear]
        tools_fit = (
            [b.cget("text") for b in tools] == ["网页→MD", "PDF 工具", "YouTube→MD"]
            and all(b.winfo_ismapped() for b in left_btns + tools)
            and max(b.winfo_x() + b.winfo_width() for b in left_btns) <= min(b.winfo_x() for b in tools) + 1
            and all(b.winfo_x() + b.winfo_width() <= ff.winfo_width() + 1 for b in tools)
        )
        action_btns = [w for w in af.winfo_children() if isinstance(w, ttk.Button)]
        actions_fit = (
            all(b.winfo_ismapped() and b.winfo_x() + b.winfo_width() <= af.winfo_width() + 1 for b in action_btns)
            and app._btn_history.winfo_ismapped() == 1
        )
        hist_ok = (
            hasattr(app, "_btn_history")
            and app._btn_history.cget("text") == "历史"
            and bool(app._btn_history.cget("command"))
            and app._btn_history.winfo_ismapped() == 1
        )
        changed = _real_state_changed(real_before)
        checks = {
            "窗口940宽": win_w == 940 and win_h == 620,
            "8场景按钮行内不溢出": scene_fit,
            "3工具按钮与左侧按钮不重叠": tools_fit,
            "操作行(含历史)不溢出": actions_fit,
            "历史按钮存在且可见": hist_ok,
            "真实config/queue_state/output_history未被触碰": not changed,
        }
        record("T15", name, all(checks.values()),
               f"{checks}; win={win_w}x{win_h}; scene_frame_w={sf.winfo_width()} top_w={tf.winfo_width()}; "
               f"files_w={ff.winfo_width()} actions_w={af.winfo_width()}; "
               f"scenes={[(b.cget('text'), b.winfo_x(), b.winfo_width()) for b in scenes]}; "
               f"actions={[(b.cget('text'), b.winfo_x(), b.winfo_width()) for b in action_btns]}; changed={changed}")
    except Exception as exc:
        record("T15", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        config_mod.ROOT = orig["root"]
        config_mod.CONFIG_PATH = orig["cfg"]
        config_mod._cache = orig["cache"]
        logging_setup.LOG_DIR = orig["log_dir"]
        logging_setup.LOG_FILE = orig["log_file"]
        logging_setup.write = orig["write"]
        mw.messagebox.showinfo = orig["showinfo"]
        mw.messagebox.showwarning = orig["showwarning"]
        mw.messagebox.showerror = orig["showerror"]
        if _real_state_changed(real_before):
            _restore_real_state(real_before)
        shutil.rmtree(tmp, ignore_errors=True)


def t16():
    name = "主窗口补充：关闭时不用空串覆盖 config.last_output_dir；打开输出文件夹回退历史最近成功目录"
    import json as _json
    import tkinter as tk
    import ui.main_window as mw
    from core import config as config_mod
    from core import logging_setup
    from ui._history_helpers import append_history, latest_success_dir, load_history

    tmp = ROOT / "tmp" / ("v12_history_close_" + uuid.uuid4().hex[:6])
    fake_root = tmp / "project_root"
    fake_root.mkdir(parents=True)
    prev_dir = tmp / "prev_out"; prev_dir.mkdir()
    hist_dir = tmp / "hist_out"; hist_dir.mkdir()
    fail_dir = tmp / "fail_out"; fail_dir.mkdir()
    (tmp / "config.json").write_text(
        _json.dumps({"last_output_dir": str(prev_dir), "window_geometry": ""}, ensure_ascii=False),
        encoding="utf-8",
    )
    real_before = _snapshot_real_state()
    orig_startfile = getattr(os, "startfile", None)
    had_startfile = hasattr(os, "startfile")
    orig = {
        "root": config_mod.ROOT, "cfg": config_mod.CONFIG_PATH, "cache": config_mod._cache,
        "log_dir": logging_setup.LOG_DIR, "log_file": logging_setup.LOG_FILE,
        "write": logging_setup.write,
        "showinfo": mw.messagebox.showinfo, "showwarning": mw.messagebox.showwarning,
        "showerror": mw.messagebox.showerror,
    }
    app = None
    try:
        config_mod.ROOT = fake_root
        config_mod.CONFIG_PATH = tmp / "config.json"
        config_mod._cache = None
        logging_setup.LOG_DIR = tmp / "logs"
        logging_setup.LOG_FILE = tmp / "logs" / "app.log"
        logging_setup.write = lambda level, msg: None
        boxes = {"info": [], "warning": [], "error": []}
        mw.messagebox.showinfo = lambda *a, **k: boxes["info"].append(a) or "ok"
        mw.messagebox.showwarning = lambda *a, **k: boxes["warning"].append(a) or "ok"
        mw.messagebox.showerror = lambda *a, **k: boxes["error"].append(a) or "ok"
        started = []
        os.startfile = lambda p: started.append(p)
        try:
            app = mw.MainWindow()
        except tk.TclError as exc:
            record("T16", name, False, f"无 Tk 环境：{exc}", skipped=True)
            return
        app.withdraw()
        app.update_idletasks()
        # 观察 _on_close 的落盘行为但不真销毁窗口（后续还要测回退打开）
        app.destroy = lambda: None

        def cfg_last():
            try:
                return _json.loads((tmp / "config.json").read_text(encoding="utf-8")).get("last_output_dir", "")
            except Exception:
                return None

        app.queue_model.clear()
        app.out_dir_var.set("")
        app._last_opened_dir = ""
        app._on_close()
        preserve_ok = cfg_last() == str(prev_dir)
        reloaded = config_mod.load()
        preserve_cache_ok = str(reloaded.get("last_output_dir") or "") == str(prev_dir)

        hist_file = fake_root / "output_history.json"
        append_history(
            hist_file,
            {"time": "2026-12-31T20:10:00+08:00", "target": "pdf", "target_label": "PDF",
             "total": 1, "success": 1, "failed": 0, "cancelled": 0, "skipped": 0,
             "output_dirs": [str(hist_dir)], "summary": "a.docx"},
            warn=lambda m: None,
        )
        append_history(
            hist_file,
            {"time": "2026-12-31T20:20:00+08:00", "target": "pdf", "target_label": "PDF",
             "total": 1, "success": 0, "failed": 1, "cancelled": 0, "skipped": 0,
             "output_dirs": [str(fail_dir)], "summary": "b.docx"},
            warn=lambda m: None,
        )
        latest_ok = latest_success_dir(load_history(hist_file, warn=lambda m: None)) == str(hist_dir)

        app.out_dir_var.set("")
        app._last_opened_dir = ""
        app._on_close()
        history_close_ok = cfg_last() == str(hist_dir)
        still_prev_history = latest_ok

        # 打开输出文件夹：无队列 / 无 _last_opened_dir / 输出目录框为空 → 回退历史最近成功目录
        app.queue_model.clear()
        app.out_dir_var.set("")
        app._last_opened_dir = ""
        started.clear()
        n_info = len(boxes["info"])
        app._open_output_folder()
        open_fallback_ok = (
            started == [str(hist_dir)]
            and len(boxes["info"]) == n_info
            and len(boxes["warning"]) == 0
            and "已打开输出文件夹" in app.status_var.get()
        )

        # 历史里只有失败记录（无成功）→ 不回退成功目录，保持原提示
        hist_file.unlink()
        append_history(
            hist_file,
            {"time": "2026-12-31T20:30:00+08:00", "target": "pdf", "total": 1, "success": 0,
             "failed": 1, "output_dirs": [str(fail_dir)], "summary": "c.docx"},
            warn=lambda m: None,
        )
        started.clear()
        n_info = len(boxes["info"])
        app._open_output_folder()
        fail_only_prompt_ok = (
            started == []
            and len(boxes["info"]) == n_info + 1
            and boxes["info"][-1][0] == "打开输出文件夹"
        )

        # 完全没有历史 → 保持原提示
        hist_file.unlink()
        started.clear()
        n_info = len(boxes["info"])
        app._open_output_folder()
        no_history_prompt_ok = (
            started == []
            and len(boxes["info"]) == n_info + 1
            and boxes["info"][-1][0] == "打开输出文件夹"
        )

        changed = _real_state_changed(real_before)
        checks = {
            "关闭时保留原config.last_output_dir": preserve_ok and preserve_cache_ok,
            "关闭时回退历史最近成功目录(跳过更新失败记录)": history_close_ok and still_prev_history,
            "打开输出文件夹回退历史最近成功目录": open_fallback_ok,
            "历史只有失败记录时保持原提示": fail_only_prompt_ok,
            "无历史时保持原提示": no_history_prompt_ok,
            "真实config/queue_state/output_history未被触碰": not changed,
        }
        record("T16", name, all(checks.values()),
               f"{checks}; cfg_last={cfg_last()!r}; started={started}; changed={changed}")
    except Exception as exc:
        record("T16", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        if app is not None:
            try:
                tk.Misc.destroy(app)
            except Exception:
                pass
        config_mod.ROOT = orig["root"]
        config_mod.CONFIG_PATH = orig["cfg"]
        config_mod._cache = orig["cache"]
        logging_setup.LOG_DIR = orig["log_dir"]
        logging_setup.LOG_FILE = orig["log_file"]
        logging_setup.write = orig["write"]
        mw.messagebox.showinfo = orig["showinfo"]
        mw.messagebox.showwarning = orig["showwarning"]
        mw.messagebox.showerror = orig["showerror"]
        if had_startfile:
            os.startfile = orig_startfile
        else:
            try:
                del os.startfile
            except AttributeError:
                pass
        if _real_state_changed(real_before):
            _restore_real_state(real_before)
        shutil.rmtree(tmp, ignore_errors=True)


def t17():
    name = "拖放：根窗口与队列树都注册；不存在路径→added=0/中文原因/警告/refuse；合法zip默认extract；重复投递只入队一次"
    import tkinter as tk
    import types
    import zipfile
    import ui.main_window as mw
    from core import config as config_mod
    from core import logging_setup
    from ui.queue_model import QueueModel

    tmp = ROOT / "tmp" / ("v12_archive_drop_" + uuid.uuid4().hex[:6])
    fake_root = tmp / "project_root"
    fake_root.mkdir(parents=True)
    real_before = _snapshot_real_state()
    orig = {
        "root": config_mod.ROOT, "cfg": config_mod.CONFIG_PATH, "cache": config_mod._cache,
        "log_dir": logging_setup.LOG_DIR, "log_file": logging_setup.LOG_FILE,
        "write": logging_setup.write,
        "showinfo": mw.messagebox.showinfo, "showwarning": mw.messagebox.showwarning,
        "showerror": mw.messagebox.showerror,
    }
    app = None
    try:
        config_mod.ROOT = fake_root
        config_mod.CONFIG_PATH = tmp / "config.json"
        config_mod._cache = None
        logging_setup.LOG_DIR = tmp / "logs"
        logging_setup.LOG_FILE = tmp / "logs" / "app.log"
        log_lines = []
        logging_setup.write = lambda level, msg: log_lines.append(f"{level}:{msg}")
        boxes = []
        mw.messagebox.showinfo = lambda *a, **k: boxes.append(("info", a)) or "ok"
        mw.messagebox.showwarning = lambda *a, **k: boxes.append(("warning", a)) or "ok"
        mw.messagebox.showerror = lambda *a, **k: boxes.append(("error", a)) or "ok"

        # 直接记录 drop_target_register 被调用到哪些控件上（包装后仍调用原实现）
        reg_calls = []
        cls_root = mw._BaseTk
        root_had = "drop_target_register" in cls_root.__dict__
        root_saved = cls_root.__dict__.get("drop_target_register")
        root_fn = getattr(cls_root, "drop_target_register")
        tree_cls = mw.ttk.Treeview
        tree_had = "drop_target_register" in tree_cls.__dict__
        tree_saved = tree_cls.__dict__.get("drop_target_register")
        tree_fn = getattr(tree_cls, "drop_target_register")

        def _rec_reg(orig_fn):
            def _wrapped(widget, *types_, **kwargs):
                reg_calls.append((widget, tuple(types_)))
                return orig_fn(widget, *types_, **kwargs)
            return _wrapped

        cls_root.drop_target_register = _rec_reg(root_fn)
        tree_cls.drop_target_register = _rec_reg(tree_fn)
        try:
            try:
                app = mw.MainWindow()
            except tk.TclError as exc:
                record("T17", name, False, f"无 Tk 环境：{exc}", skipped=True)
                return
        finally:
            if root_had:
                cls_root.drop_target_register = root_saved
            else:
                try:
                    delattr(cls_root, "drop_target_register")
                except AttributeError:
                    pass
            if tree_had:
                tree_cls.drop_target_register = tree_saved
            else:
                try:
                    delattr(tree_cls, "drop_target_register")
                except AttributeError:
                    pass
        app.withdraw()
        app.update_idletasks()

        dnd_files = mw.DND_FILES
        reg_root = any(w is app and dnd_files in types_ for w, types_ in reg_calls)
        reg_tree = any(w is app.tree and dnd_files in types_ for w, types_ in reg_calls)
        dnd_flags_ok = bool(app._dnd_ok) and bool(app._root_dnd_ok)
        dnd_bind_ok = callable(getattr(app, "dnd_bind", None)) and callable(getattr(app.tree, "dnd_bind", None))

        zip_path = tmp / "sample_bundle.zip"
        with zipfile.ZipFile(zip_path, "w") as zf:
            zf.writestr("inside.txt", "hello archive")
        zip_data = "{" + str(zip_path) + "}"
        ev = types.SimpleNamespace(data=zip_data)
        app._drop_dedupe = None
        r1 = app._on_drop(ev)
        valid_ok = (
            r1 == mw._DND_COPY
            and len(app.queue_model) == 1
            and app.queue_model[0].ext == "zip"
            and app._target == "extract"
            and "已添加 1 个文件" in app.status_var.get()
            and not any(b[0] == "warning" for b in boxes)
        )
        # 模拟 tree 与根窗口都收到同一次 drop：相同 data 短时内第二次只返回同一 action，不重复入队
        dup_ev = types.SimpleNamespace(data=zip_data)
        r2 = app._on_drop(dup_ev)
        dedupe_ok = r2 == mw._DND_COPY and len(app.queue_model) == 1

        app._clear_queue()
        app._drop_dedupe = None
        ghost = tmp / "ghost_inside_archive.txt"
        ghost_data = "{" + str(ghost) + "}"
        n_boxes = len(boxes)
        n_logs = len(log_lines)
        app.status_var.set("SENTINEL")
        r3 = app._on_drop(types.SimpleNamespace(data=ghost_data))
        new_logs = " | ".join(log_lines[n_logs:])
        new_boxes = boxes[n_boxes:]
        invalid_ok = (
            r3 == mw._DND_REFUSE
            and len(app.queue_model) == 0
            and app.queue_model.last_nonexistent == 1
            and "没有新增文件" in app.status_var.get()
            and "不存在或不是本机文件" in app.status_var.get()
            and "解压到文件夹" in app.status_var.get()
            and "WARN:没有新增文件" in new_logs
            and "不存在或不是本机文件" in new_logs
            and len(new_boxes) == 1
            and new_boxes[0][0] == "warning"
            and "无法添加拖入的内容" in new_boxes[0][1][0]
            and "不存在或不是本机文件" in new_boxes[0][1][1]
        )

        # QueueModel 直接计数（不破坏现有属性/返回值）
        qm = QueueModel()
        added_mix = qm.add_paths([str(ghost), str(zip_path)])
        qm_ok = (
            added_mix == 1
            and qm.last_added == 1
            and qm.last_nonexistent == 1
            and qm.last_duplicates == 0
            and len(qm) == 1
        )
        qm2 = QueueModel()
        qm2.add_paths([str(ghost)])
        qm2_empty_ok = qm2.last_added == 0 and qm2.last_nonexistent == 1 and len(qm2) == 0

        # 混合拖放（1 个不存在 + 1 个合法 zip）：合法项仍入队、返回 copy
        app._drop_dedupe = None
        mixed_data = ghost_data + " " + zip_data
        r4 = app._on_drop(types.SimpleNamespace(data=mixed_data))
        mixed_ok = r4 == mw._DND_COPY and len(app.queue_model) == 1 and app.queue_model.last_nonexistent == 1

        # 忙碌 / closing 保护照旧
        app._busy = True
        app.status_var.set("SENTINEL")
        r5 = app._on_drop(types.SimpleNamespace(data=zip_data))
        busy_ok = r5 == mw._DND_REFUSE and "正在转换中，暂不能添加文件" in app.status_var.get() and len(app.queue_model) == 1
        app._busy = False
        app._closing = True
        r6 = app._on_drop(types.SimpleNamespace(data=zip_data))
        app._closing = False
        closing_ok = r6 == mw._DND_REFUSE

        changed = _real_state_changed(real_before)
        checks = {
            "根窗口注册拖放目标": reg_root,
            "队列tree仍注册拖放目标": reg_tree,
            "DnD标志/绑定可用": dnd_flags_ok and dnd_bind_ok,
            "合法zip拖放入队且默认extract": valid_ok,
            "重复投递同一次drop只入队一次": dedupe_ok,
            "无效拖放refuse+原因+状态栏+日志+警告": invalid_ok,
            "QueueModel.last_nonexistent计数": qm_ok and qm2_empty_ok,
            "混合拖放合法项入队": mixed_ok,
            "忙碌/closing保护": busy_ok and closing_ok,
            "真实config/queue_state/output_history未被触碰": not changed,
        }
        record("T17", name, all(checks.values()),
               f"{checks}; reg_targets={[('root' if w is app else ('tree' if w is app.tree else str(w))) for w, _ in reg_calls]}; "
               f"r1={r1}, r2={r2}, r3={r3}, r4={r4}, r5={r5}, r6={r6}; changed={changed}")
    except Exception as exc:
        record("T17", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        config_mod.ROOT = orig["root"]
        config_mod.CONFIG_PATH = orig["cfg"]
        config_mod._cache = orig["cache"]
        logging_setup.LOG_DIR = orig["log_dir"]
        logging_setup.LOG_FILE = orig["log_file"]
        logging_setup.write = orig["write"]
        mw.messagebox.showinfo = orig["showinfo"]
        mw.messagebox.showwarning = orig["showwarning"]
        mw.messagebox.showerror = orig["showerror"]
        if _real_state_changed(real_before):
            _restore_real_state(real_before)
        shutil.rmtree(tmp, ignore_errors=True)


def t18():
    name = "Ctrl+V：剪贴板helper(pywin32→ctypes/异常安全)；文件列表入队；空剪贴板提示；输入框不拦截文本；忙碌提示"
    import tkinter as tk
    import types as _types
    import ui.main_window as mw
    import ui._clipboard_helpers as ch
    from core import config as config_mod
    from core import logging_setup

    tmp = ROOT / "tmp" / ("v12_paste_" + uuid.uuid4().hex[:6])
    fake_root = tmp / "project_root"
    fake_root.mkdir(parents=True)
    src_a = tmp / "paste_a.docx"; src_a.write_bytes(b"x")
    src_b = tmp / "paste_b.docx"; src_b.write_bytes(b"x")
    a, b = str(src_a), str(src_b)
    real_before = _snapshot_real_state()
    orig = {
        "root": config_mod.ROOT, "cfg": config_mod.CONFIG_PATH, "cache": config_mod._cache,
        "log_dir": logging_setup.LOG_DIR, "log_file": logging_setup.LOG_FILE,
        "write": logging_setup.write,
        "showinfo": mw.messagebox.showinfo, "showwarning": mw.messagebox.showwarning,
        "showerror": mw.messagebox.showerror,
    }
    orig_win32 = ch._read_with_win32clipboard
    orig_ctypes = ch._read_with_ctypes
    app = None
    try:
        # ---- helper 纯逻辑：后端选择 / 去重 / 异常安全 ----
        def _raise():
            raise RuntimeError("clipboard busy (mock)")

        ch._read_with_win32clipboard = lambda: [a, a, f'"{b}"', "  "]
        ch._read_with_ctypes = lambda: None
        h1 = ch.read_clipboard_files() == [a, b]
        ch._read_with_win32clipboard = _raise
        ch._read_with_ctypes = lambda: [b]
        h2 = ch.read_clipboard_files() == [b]
        ch._read_with_win32clipboard = lambda: None
        ch._read_with_ctypes = _raise
        h3 = ch.read_clipboard_files() == []
        ch._read_with_win32clipboard = _raise
        ch._read_with_ctypes = _raise
        h4 = ch.read_clipboard_files() == []
        ch._read_with_win32clipboard = lambda: []
        ch._read_with_ctypes = _raise
        h5 = ch.read_clipboard_files() == []
        helper_ok = h1 and h2 and h3 and h4 and h5
        ch._read_with_win32clipboard = orig_win32
        ch._read_with_ctypes = orig_ctypes
        try:
            real_read_ok = isinstance(ch.read_clipboard_files(), list)
        except Exception:
            real_read_ok = False

        # ---- 主窗口 Ctrl+V ----
        config_mod.ROOT = fake_root
        config_mod.CONFIG_PATH = tmp / "config.json"
        config_mod._cache = None
        logging_setup.LOG_DIR = tmp / "logs"
        logging_setup.LOG_FILE = tmp / "logs" / "app.log"
        logging_setup.write = lambda level, msg: None
        mw.messagebox.showinfo = lambda *a, **k: "ok"
        mw.messagebox.showwarning = lambda *a, **k: "ok"
        mw.messagebox.showerror = lambda *a, **k: "ok"
        try:
            app = mw.MainWindow()
        except tk.TclError as exc:
            record("T18", name, False, f"无 Tk 环境：{exc}", skipped=True)
            return
        app.withdraw()
        app.update_idletasks()
        bind_ok = bool(str(app.bind_all("<Control-v>")).strip()) and bool(str(app.bind_all("<Control-V>")).strip())

        clip = {"files": []}

        def _fake_read():
            return list(clip["files"])

        ch.read_clipboard_files = _fake_read

        # 剪贴板有文件 → 入队、返回 break
        clip["files"] = [a, b]
        app.focus_get = lambda: app.tree
        r1 = app._on_paste(_types.SimpleNamespace())
        enqueue_ok = r1 == "break" and len(app.queue_model) == 2 and "已添加 2 个文件" in app.status_var.get()

        # 空剪贴板 + 焦点不在输入控件 → 中文提示、不入队、返回 None（不 break）
        app._clear_queue()
        clip["files"] = []
        app.focus_get = lambda: app.tree
        app.status_var.set("SENTINEL")
        r2 = app._on_paste()
        empty_ok = (
            r2 is None
            and "剪贴板里没有文件" in app.status_var.get()
            and "资源管理器" in app.status_var.get()
            and len(app.queue_model) == 0
        )

        # 焦点在输入框 + 剪贴板是文本（无文件）→ 不拦截、不改状态
        app.status_var.set("SENTINEL")
        app.focus_get = lambda: app.out_entry
        r3 = app._on_paste()
        input_entry_ok = r3 is None and app.status_var.get() == "SENTINEL"
        app.focus_get = lambda: app.log_text
        r4 = app._on_paste()
        input_text_ok = r4 is None and app.status_var.get() == "SENTINEL"

        # 忙碌：有文件也给提示、不入队
        clip["files"] = [a]
        app.focus_get = lambda: app.tree
        app._busy = True
        app.status_var.set("SENTINEL")
        r5 = app._on_paste()
        app._busy = False
        busy_ok = r5 == "break" and "正在转换中，暂不能添加文件" in app.status_var.get() and len(app.queue_model) == 0

        # 粘贴不存在的路径：不入队、中文原因、返回 break（已处理剪贴板内容）
        clip["files"] = [str(tmp / "ghost_paste.txt")]
        app.status_var.set("SENTINEL")
        r6 = app._on_paste()
        ghost_ok = r6 == "break" and len(app.queue_model) == 0 and "不存在或不是本机文件" in app.status_var.get()

        # 焦点在输入框但剪贴板有文件：文件优先入队
        clip["files"] = [a]
        app.focus_get = lambda: app.out_entry
        r7 = app._on_paste()
        entry_files_ok = r7 == "break" and len(app.queue_model) == 1

        changed = _real_state_changed(real_before)
        checks = {
            "helper后端选择/去重/异常安全": helper_ok,
            "helper真实读取不抛异常": real_read_ok,
            "Ctrl+V 绑定已注册": bind_ok,
            "剪贴板文件列表→入队并break": enqueue_ok,
            "空剪贴板+非输入控件→中文提示": empty_ok,
            "输入框Entry里不拦截文本粘贴": input_entry_ok,
            "文本控件Text里不拦截文本粘贴": input_text_ok,
            "忙碌时中文提示且不入队": busy_ok,
            "粘贴不存在路径→中文原因": ghost_ok,
            "输入框里剪贴板有文件时仍入队": entry_files_ok,
            "真实config/queue_state/output_history未被触碰": not changed,
        }
        record("T18", name, all(checks.values()),
               f"{checks}; r1={r1}, r2={r2}, r3={r3}, r4={r4}, r5={r5}, r6={r6}, r7={r7}; changed={changed}")
    except Exception as exc:
        record("T18", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        ch._read_with_win32clipboard = orig_win32
        ch._read_with_ctypes = orig_ctypes
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        config_mod.ROOT = orig["root"]
        config_mod.CONFIG_PATH = orig["cfg"]
        config_mod._cache = orig["cache"]
        logging_setup.LOG_DIR = orig["log_dir"]
        logging_setup.LOG_FILE = orig["log_file"]
        logging_setup.write = orig["write"]
        mw.messagebox.showinfo = orig["showinfo"]
        mw.messagebox.showwarning = orig["showwarning"]
        mw.messagebox.showerror = orig["showerror"]
        if _real_state_changed(real_before):
            _restore_real_state(real_before)
        shutil.rmtree(tmp, ignore_errors=True)


def t19():
    name = "回归：940×620 布局不变（8场景/3工具/历史按钮）+ 根窗口拖放目标与 Ctrl+V 绑定已注册"
    import tkinter as tk
    from tkinter import ttk
    import ui.main_window as mw
    from core import config as config_mod
    from core import logging_setup

    tmp = ROOT / "tmp" / ("v12_archive_layout_" + uuid.uuid4().hex[:6])
    fake_root = tmp / "project_root"
    fake_root.mkdir(parents=True)
    real_before = _snapshot_real_state()
    orig = {
        "root": config_mod.ROOT, "cfg": config_mod.CONFIG_PATH, "cache": config_mod._cache,
        "log_dir": logging_setup.LOG_DIR, "log_file": logging_setup.LOG_FILE,
        "write": logging_setup.write,
        "showinfo": mw.messagebox.showinfo, "showwarning": mw.messagebox.showwarning,
        "showerror": mw.messagebox.showerror,
    }
    app = None
    try:
        config_mod.ROOT = fake_root
        config_mod.CONFIG_PATH = tmp / "config.json"
        config_mod._cache = None
        logging_setup.LOG_DIR = tmp / "logs"
        logging_setup.LOG_FILE = tmp / "logs" / "app.log"
        logging_setup.write = lambda level, msg: None
        mw.messagebox.showinfo = lambda *a, **k: "ok"
        mw.messagebox.showwarning = lambda *a, **k: "ok"
        mw.messagebox.showerror = lambda *a, **k: "ok"
        try:
            app = mw.MainWindow()
        except tk.TclError as exc:
            record("T19", name, False, f"无 Tk 环境：{exc}", skipped=True)
            return
        app.geometry("940x620")
        app.deiconify()
        for _ in range(3):
            app.update_idletasks()
            app.update()
        win_w = app.winfo_width()
        win_h = app.winfo_height()
        scenes = app._scenario_buttons
        tools = app._tool_buttons
        sf = app._scene_frame
        ff = app._files_frame
        tf = app._top_frame
        af = app._actions_frame
        scene_fit = (
            len(scenes) == 8
            and all(b.winfo_ismapped() and b.winfo_x() + b.winfo_width() <= sf.winfo_width() + 1 for b in scenes)
            and sf.winfo_x() + sf.winfo_width() <= tf.winfo_width() + 1
        )
        left_btns = [app._btn_add_files, app._btn_add_folder, app._btn_remove, app._btn_clear]
        tools_fit = (
            [b.cget("text") for b in tools] == ["网页→MD", "PDF 工具", "YouTube→MD"]
            and all(b.winfo_ismapped() for b in left_btns + tools)
            and max(b.winfo_x() + b.winfo_width() for b in left_btns) <= min(b.winfo_x() for b in tools) + 1
            and all(b.winfo_x() + b.winfo_width() <= ff.winfo_width() + 1 for b in tools)
        )
        action_btns = [w for w in af.winfo_children() if isinstance(w, ttk.Button)]
        actions_fit = (
            all(b.winfo_ismapped() and b.winfo_x() + b.winfo_width() <= af.winfo_width() + 1 for b in action_btns)
            and app._btn_history.winfo_ismapped() == 1
        )
        bind_ok = bool(str(app.bind_all("<Control-v>")).strip()) and bool(str(app.bind_all("<Control-V>")).strip())
        dnd_ok = bool(getattr(app, "_dnd_ok", False)) and bool(getattr(app, "_root_dnd_ok", False))
        dnd_fns = callable(getattr(app, "drop_target_register", None)) and callable(getattr(app.tree, "drop_target_register", None))
        changed = _real_state_changed(real_before)
        checks = {
            "窗口940宽": win_w == 940 and win_h == 620,
            "8场景按钮行内不溢出": scene_fit,
            "3工具按钮与左侧按钮不重叠": tools_fit,
            "操作行(含历史)不溢出": actions_fit,
            "根窗口与tree拖放目标注册": dnd_ok and dnd_fns,
            "Ctrl+V(及Ctrl+Shift+V)全局绑定存在": bind_ok,
            "真实config/queue_state/output_history未被触碰": not changed,
        }
        record("T19", name, all(checks.values()),
               f"{checks}; win={win_w}x{win_h}; scene_frame_w={sf.winfo_width()} top_w={tf.winfo_width()}; "
               f"files_w={ff.winfo_width()} actions_w={af.winfo_width()}; changed={changed}")
    except Exception as exc:
        record("T19", name, False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}")
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        config_mod.ROOT = orig["root"]
        config_mod.CONFIG_PATH = orig["cfg"]
        config_mod._cache = orig["cache"]
        logging_setup.LOG_DIR = orig["log_dir"]
        logging_setup.LOG_FILE = orig["log_file"]
        logging_setup.write = orig["write"]
        mw.messagebox.showinfo = orig["showinfo"]
        mw.messagebox.showwarning = orig["showwarning"]
        mw.messagebox.showerror = orig["showerror"]
        if _real_state_changed(real_before):
            _restore_real_state(real_before)
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------- 本地 AI 整理（v1.3 / 先引擎后核验） ----------------
def _aimd_patches(am, **replace):
    """临时替换 ai_md_engine 模块属性，返回恢复函数。"""
    saved = {}

    def restore():
        for k, v in saved.items():
            try:
                setattr(am, k, v)
            except Exception:
                pass

    for k, v in replace.items():
        saved[k] = getattr(am, k)
        setattr(am, k, v)
    return restore


def t20():
    name = "ai_md 注册/能力/标签/默认目标：图片与 PDF 目标首位为 ai_md（AI 整理（Markdown））"
    try:
        import ui.main_window as mw
        from core import registry
        import engines.ai_md_engine as am

        eng = [e for e in registry.all_engines() if e.id == "ai_md"]
        caps_ok = bool(eng) and all(
            "ai_md" in eng[0].capabilities.get(x, set()) for x in ("png", "jpg", "jpeg", "bmp", "tif", "tiff", "webp", "pdf")
        )
        old_avail = am.AIMarkdownEngine.available
        try:
            am.AIMarkdownEngine.available = lambda self: (True, "", "test")
            registry.invalidate()
            tgt_png = registry.targets("png", refresh=True)
            tgt_pdf = registry.targets("pdf", refresh=True)
            common = registry.common_targets(["png", "pdf"], refresh=True)
        finally:
            am.AIMarkdownEngine.available = old_avail
            registry.invalidate()
        first_ok = tgt_png[:1] == ["ai_md"] and tgt_pdf[:1] == ["ai_md"] and common[:1] == ["ai_md"]
        labels_ok = mw.TARGET_LABELS.get("ai_md") == "AI 整理（Markdown）"
        privacy_ok = "本地 AI 整理已启用" in mw.PRIVACY_TEXT and "AI 未启用" not in mw.PRIVACY_TEXT
        ok = bool(eng) and caps_ok and first_ok and labels_ok and privacy_ok
        record("T20", name, ok,
               f"engines={[e.id for e in eng]}; caps_ok={caps_ok}; png={tgt_png[:4]}; pdf={tgt_pdf[:4]}; "
               f"common(png,pdf)={common[:4]}; label={mw.TARGET_LABELS.get('ai_md')}; privacy={mw.PRIVACY_TEXT}")
    except Exception as exc:
        record("T20", name, False, f"{type(exc).__name__}: {exc}")


def t21():
    name = "AI 整理（图片）：先 RapidOCR 再 AI；请求含参考文本+原图 base64、无围栏输出、参数正确"
    try:
        import base64
        from PIL import Image
        from core.job import Job
        from engines.base import JobContext
        import engines.ai_md_engine as am

        tmp = ROOT / "tmp" / ("v12_aimd_img_" + uuid.uuid4().hex[:6])
        tmp.mkdir(parents=True, exist_ok=True)
        img = tmp / "shot.png"
        Image.new("RGB", (120, 80), "white").save(img)
        scratch = tmp / "scratch"
        scratch.mkdir()
        job = Job(src=str(img), target="ai_md", output_dir=str(tmp / "out"))
        logs = []
        ctx = JobContext(job, scratch, threading.Event(), log=logs.append, progress=lambda v: None, config={})
        order, http_calls, ocr_calls = [], [], []

        def fake_ensure(**kw):
            return True, "", {"models": [{"name": "qwen3-vl:4b-instruct"}]}

        def fake_ocr(rapid, ctx_, image, label, started, state):
            order.append("ocr")
            ocr_calls.append((Path(image).name, label))
            state["ocr_called"] = True
            return "OCR 参考：口 噪声 / 姓名 数值 / 张三 12"

        def fake_http(url, payload=None, timeout=5.0):
            if "/api/chat" in url:
                order.append("http")
                http_calls.append((url, payload, timeout))
                return 200, {"message": {"content": "```markdown\n# 图片标题\n\n| 名称 | 数值 |\n|---|---|\n| 甲 | 1 |\n```"}}
            return 200, {"version": "0.40.8"}

        restore = _aimd_patches(am, _ensure_ollama=fake_ensure, _ocr_reference=fake_ocr, _http_json=fake_http)
        try:
            outs = am.AIMarkdownEngine().convert(job, ctx)
            text = Path(outs[0]).read_text(encoding="utf-8")
            img_paths = [Path(p) for p in outs[1:]]
            asset = img_paths[0] if len(img_paths) == 1 else None
            asset_ok = bool(asset) and asset.exists() and asset.stat().st_size > 0 and asset.name.startswith("ai_src_") and asset.suffix == ".jpg"
            if asset_ok:
                with Image.open(asset) as _im:
                    _im.verify()
            link = f"![原图]({asset.name})" if asset else "![原图](缺失)"
            url, payload, timeout = http_calls[0]
            opts = payload.get("options") or {}
            user_msg = payload["messages"][1]
            prompt = user_msg.get("content", "")
            images = user_msg.get("images") or []
            b64_ok = bool(images) and images[0] == base64.b64encode(img.read_bytes()).decode("ascii")
            checks = {
                "顺序先OCR后AI": order[:2] == ["ocr", "http"],
                "prompt含参考": "OCR 参考：口 噪声" in prompt and "RapidOCR" in prompt,
                "prompt含规则": all(k in prompt for k in ("以图片为准", "只输出 Markdown 正文", "不要代码块围栏", "表格", "不得编造", "不要输出无法引用的图片占位")),
                "请求原图base64": b64_ok,
                "参数": (opts.get("temperature") == 0.0 and opts.get("top_p") == 0.9 and opts.get("num_ctx") == 16384
                         and opts.get("num_predict") == 3500 and opts.get("seed") == 42 and opts.get("repeat_penalty") == 1.05),
                "流式关闭/keep_alive/model": payload.get("stream") is False and payload.get("keep_alive") == "30m"
                                             and payload.get("model") == "qwen3-vl:4b-instruct",
                "无围栏输出": text.lstrip().startswith("# 图片标题") and "```" not in text and "| 甲 | 1 |" in text,
                "超时≥120s": timeout >= 120,
                "md排第一": Path(outs[0]).suffix == ".md",
                "原图资产真实可打开": asset_ok,
                "md相对链接引用原图": link in text and text.rstrip().endswith(link) and "## 原图" in text,
            }
            record("T21", name, all(checks.values()),
                   f"{checks}; chars={len(text)}; outs={[Path(p).name for p in outs]}; order={order}; timeout={timeout}")
        finally:
            restore()
            shutil.rmtree(tmp, ignore_errors=True)
    except Exception as exc:
        record("T21", name, False, f"{type(exc).__name__}: {exc}")


def t22():
    name = "AI 整理（PDF 多页）：文本层作参考、扫描页渲染+RapidOCR；原图+参考逐页送 AI 并合并为一份 .md"
    try:
        import fitz
        from PIL import Image
        from core.job import Job
        from engines.base import JobContext
        import engines.ai_md_engine as am

        tmp = ROOT / "tmp" / ("v12_aimd_pdf_" + uuid.uuid4().hex[:6])
        tmp.mkdir(parents=True, exist_ok=True)
        scan = tmp / "scan.png"
        Image.new("RGB", (400, 240), "white").save(scan)
        pdf = tmp / "two_pages.pdf"
        doc = fitz.open()
        p1 = doc.new_page()
        p1.insert_text((72, 72), "Page one text layer has enough characters to serve as reference.", fontsize=11)
        p2 = doc.new_page()
        p2.insert_image(fitz.Rect(72, 72, 472, 312), filename=str(scan))
        doc.save(str(pdf))
        doc.close()
        scratch = tmp / "scratch"
        scratch.mkdir()
        job = Job(src=str(pdf), target="ai_md", output_dir=str(tmp / "out"))
        ctx = JobContext(job, scratch, threading.Event(), log=lambda m: None, progress=lambda v: None, config={})
        ocr_calls, http_calls = [], []

        def fake_ensure(**kw):
            return True, "", {"models": [{"name": "qwen3-vl:4b-instruct"}]}

        def fake_ocr(rapid, ctx_, image, label, started, state):
            ocr_calls.append((Path(image).name, label))
            return "OCR 扫描页参考：第二页 姓名 数值"

        def fake_http(url, payload=None, timeout=5.0):
            if "/api/chat" not in url:
                return 200, {"version": "0.40.8"}
            http_calls.append(payload)
            prompt = payload["messages"][1]["content"]
            if "第 1/2 页" in prompt:
                return 200, {"message": {"content": "# 第一页标题\n\n第一页正文"}}
            return 200, {"message": {"content": "# 第二页标题\n\n| 姓名 | 数值 |\n|---|---|\n| 张三 | 12 |"}}

        restore = _aimd_patches(am, _ensure_ollama=fake_ensure, _ocr_reference=fake_ocr, _http_json=fake_http)
        try:
            outs = am.AIMarkdownEngine().convert(job, ctx)
            text = Path(outs[0]).read_text(encoding="utf-8")
            img_paths = [Path(p) for p in outs[1:]]
            img_names = [p.name for p in img_paths]
            page_imgs_ok = (
                len(img_paths) == 2
                and img_names[0].startswith("ai_page_1_") and img_names[0].endswith(".jpg")
                and img_names[1].startswith("ai_page_2_") and img_names[1].endswith(".jpg")
                and all(p.exists() and p.stat().st_size > 0 for p in img_paths)
            )
            if page_imgs_ok:
                for _p in img_paths:
                    with Image.open(_p) as _im:
                        _im.verify()
            page_links_ok = (
                page_imgs_ok
                and f"![第 1 页]({img_names[0]})" in text
                and f"![第 2 页]({img_names[1]})" in text
                and text.index("## 第 1 页") < text.index(f"![第 1 页]({img_names[0]})") < text.index("## 第 2 页")
                and text.index(f"![第 2 页]({img_names[1]})") > text.index("## 第 2 页")
            )
            p1_prompt = http_calls[0]["messages"][1]["content"]
            p2_prompt = http_calls[1]["messages"][1]["content"]
            leftovers = [p.name for p in scratch.iterdir() if p.name.startswith("_ai_") or p.name.startswith("tmp_")]
            checks = {
                "两页都送AI": len(http_calls) == 2,
                "仅扫描页OCR": len(ocr_calls) == 1 and "第 2/2 页" in ocr_calls[0][1],
                "第1页用PyMuPDF参考": "Page one text layer has enough" in p1_prompt and "PyMuPDF 文本层" in p1_prompt,
                "第2页用OCR参考": "OCR 扫描页参考" in p2_prompt and "RapidOCR" in p2_prompt,
                "每页带原图": all(bool((m["messages"][1].get("images") or [])) for m in http_calls),
                "文档页num_predict=1200": all((m.get("options") or {}).get("num_predict") == 1200 for m in http_calls),
                "合并标题": text.startswith("# two_pages") and "## 第 1 页" in text and "## 第 2 页" in text,
                "两页内容": "# 第一页标题" in text and "# 第二页标题" in text and "| 张三 | 12 |" in text,
                "临时图清理": not leftovers,
                "md排第一": Path(outs[0]).suffix == ".md",
                "每页页面图资产真实可打开": page_imgs_ok,
                "每页md相对链接对应": page_links_ok,
            }
            record("T22", name, all(checks.values()), f"{checks}; chars={len(text)}; leftovers={leftovers}; out={outs[0]}")
        finally:
            restore()
            shutil.rmtree(tmp, ignore_errors=True)
    except Exception as exc:
        record("T22", name, False, f"{type(exc).__name__}: {exc}")


def t23():
    name = "AI 失败回退：单页/图片 AI 出错回退引擎基础文本并写 WARN（任务仍 success，不丢结果）"
    try:
        import fitz
        from PIL import Image
        from core import logging_setup
        from core.job import Job
        from engines.base import JobContext, ConversionError
        import engines.ai_md_engine as am

        tmp = ROOT / "tmp" / ("v12_aimd_fb_" + uuid.uuid4().hex[:6])
        tmp.mkdir(parents=True, exist_ok=True)
        img = tmp / "pic.png"
        Image.new("RGB", (120, 80), "white").save(img)
        warn_file = []
        orig_write = logging_setup.write

        def fake_ensure(**kw):
            return True, "", {"models": [{"name": "qwen3-vl:4b-instruct"}]}

        def fake_ocr_fb(rapid, ctx_, image, label, started, state):
            return "OCR 回退基础文本 456"

        def fail_http(url, payload=None, timeout=5.0):
            raise ConversionError("本地 AI 请求超时（180 秒）：mock")

        logging_setup.write = lambda level, msg: warn_file.append((level, str(msg)))
        restore = _aimd_patches(am, _ensure_ollama=fake_ensure, _ocr_reference=fake_ocr_fb, _http_json=fail_http)
        try:
            scratch = tmp / "s1"
            scratch.mkdir()
            job = Job(src=str(img), target="ai_md", output_dir=str(tmp / "out"))
            logs = []
            ctx = JobContext(job, scratch, threading.Event(), log=logs.append, progress=lambda v: None, config={})
            outs = am.AIMarkdownEngine().convert(job, ctx)
            text1 = Path(outs[0]).read_text(encoding="utf-8")
            checks = {
                "图片回退含基础文本": "OCR 回退基础文本 456" in text1 and "本地 AI 核验失败" in text1 and "RapidOCR基础文本" in text1,
                "图片WARN日志": any("WARN" in l for l in logs) and any(lv == "WARN" and "AI 核验失败" in m for lv, m in warn_file),
            }
            # 两页文本 PDF：第 1 页 AI 成功、第 2 页 AI 失败 → 第 2 页回退 PyMuPDF 基础文本
            pdf = tmp / "two.pdf"
            doc = fitz.open()
            doc.new_page().insert_text((72, 72), "First page AI success text layer content here.", fontsize=11)
            doc.new_page().insert_text((72, 72), "Second page fallback base text layer content.", fontsize=11)
            doc.save(str(pdf))
            doc.close()

            def mixed_http(url, payload=None, timeout=5.0):
                prompt = payload["messages"][1]["content"]
                if "第 2/2 页" in prompt:
                    raise ConversionError("本地 AI 服务返回 HTTP 500：mock")
                return 200, {"message": {"content": "# 第一页 AI 标题\n\n第一页正文"}}

            am._http_json = mixed_http
            scratch2 = tmp / "s2"
            scratch2.mkdir()
            job2 = Job(src=str(pdf), target="ai_md", output_dir=str(tmp / "out2"))
            logs2 = []
            ctx2 = JobContext(job2, scratch2, threading.Event(), log=logs2.append, progress=lambda v: None, config={})
            outs2 = am.AIMarkdownEngine().convert(job2, ctx2)
            text2 = Path(outs2[0]).read_text(encoding="utf-8")
            checks["PDF第2页回退基础文本"] = (
                "# 第一页 AI 标题" in text2 and "Second page fallback base text layer content." in text2
                and "本地 AI 核验失败" in text2 and "PyMuPDF 文本层基础文本" in text2
            )
            checks["PDF WARN日志"] = any("第 2/2 页" in l and "WARN" in l for l in logs2)
            record("T23", name, all(checks.values()), f"{checks}; image_chars={len(text1)}; pdf_chars={len(text2)}")
        finally:
            restore()
            logging_setup.write = orig_write
            shutil.rmtree(tmp, ignore_errors=True)
    except Exception as exc:
        record("T23", name, False, f"{type(exc).__name__}: {exc}")


def t24():
    name = "AI 整理取消：取消不落入 fallback，不写产物、不处理后续页，临时图清理"
    try:
        import fitz
        from PIL import Image
        from core.job import Job
        from engines.base import JobContext, CancelledError
        import engines.ai_md_engine as am

        tmp = ROOT / "tmp" / ("v12_aimd_cancel_" + uuid.uuid4().hex[:6])
        tmp.mkdir(parents=True, exist_ok=True)
        img = tmp / "pic.png"
        Image.new("RGB", (80, 60), "white").save(img)
        counters = {"ocr": 0, "http": 0}

        def fake_ensure(**kw):
            return True, "", {"models": [{"name": "qwen3-vl:4b-instruct"}]}

        def fake_ocr(rapid, ctx_, image, label, started, state):
            counters["ocr"] += 1
            return "OCR 基础"

        orig_ensure = am._ensure_ollama
        orig_ocr = am._ocr_reference
        orig_http = am._http_json
        am._ensure_ollama = fake_ensure
        am._ocr_reference = fake_ocr
        checks = {}
        try:
            # A：开始前已取消 → 不调用 OCR/AI
            ev = threading.Event(); ev.set()
            scratch = tmp / "sA"; scratch.mkdir()
            job = Job(src=str(img), target="ai_md", output_dir=str(tmp / "oA"))
            ctx = JobContext(job, scratch, ev, log=lambda m: None, progress=lambda v: None, config={})
            raised = ""
            try:
                am.AIMarkdownEngine().convert(job, ctx)
            except CancelledError:
                raised = "CancelledError"
            checks["开始前取消"] = raised == "CancelledError" and counters["ocr"] == 0 and counters["http"] == 0 and not list(scratch.glob("*.md"))

            # B：AI 返回后已取消 → 抛 CancelledError，不写 fallback 输出
            ev2 = threading.Event()
            scratch2 = tmp / "sB"; scratch2.mkdir()
            job2 = Job(src=str(img), target="ai_md", output_dir=str(tmp / "oB"))
            ctx2 = JobContext(job2, scratch2, ev2, log=lambda m: None, progress=lambda v: None, config={})

            def http_set_cancel(url, payload=None, timeout=5.0):
                counters["http"] += 1
                ev2.set()
                return 200, {"message": {"content": "# 不应落盘"}}

            am._http_json = http_set_cancel
            raised2 = ""
            try:
                am.AIMarkdownEngine().convert(job2, ctx2)
            except CancelledError:
                raised2 = "CancelledError"
            leftover2 = [p.name for p in scratch2.iterdir()]
            checks["AI后取消不落fallback"] = raised2 == "CancelledError" and not list(scratch2.glob("*.md")) and not leftover2

            # C：两页 PDF 第 1 页后取消 → 第 2 页不处理，不写产物，无临时图残留
            pdf = tmp / "two.pdf"
            doc = fitz.open()
            doc.new_page().insert_text((72, 72), "Page one long enough text layer content for cancel test.", fontsize=11)
            doc.new_page().insert_text((72, 72), "Page two long enough text layer content for cancel test.", fontsize=11)
            doc.save(str(pdf)); doc.close()
            ev3 = threading.Event()
            scratch3 = tmp / "sC"; scratch3.mkdir()
            job3 = Job(src=str(pdf), target="ai_md", output_dir=str(tmp / "oC"))
            ctx3 = JobContext(job3, scratch3, ev3, log=lambda m: None, progress=lambda v: None, config={})
            pdf_calls = []

            def http_pdf_cancel(url, payload=None, timeout=5.0):
                pdf_calls.append(payload["messages"][1]["content"])
                ev3.set()
                return 200, {"message": {"content": "# 第一页"}}

            am._http_json = http_pdf_cancel
            raised3 = ""
            try:
                am.AIMarkdownEngine().convert(job3, ctx3)
            except CancelledError:
                raised3 = "CancelledError"
            leftover3 = [p.name for p in scratch3.iterdir()]
            checks["PDF页间取消"] = raised3 == "CancelledError" and len(pdf_calls) == 1 and not list(scratch3.glob("*.md")) and not leftover3
            record("T24", name, all(checks.values()), f"{checks}; leftover2={leftover2}; leftover3={leftover3}; pdf_calls={len(pdf_calls)}")
        finally:
            am._ensure_ollama = orig_ensure
            am._ocr_reference = orig_ocr
            am._http_json = orig_http
            shutil.rmtree(tmp, ignore_errors=True)
    except Exception as exc:
        record("T24", name, False, f"{type(exc).__name__}: {exc}")


def t25():
    name = "Ollama 不可用/模型缺失：可操作中文提示（ollama serve / ollama pull）、转换前预检不调 AI"
    try:
        from core.job import Job
        from engines.base import JobContext, ConversionError
        import engines.ai_md_engine as am

        saved = {k: getattr(am, k) for k in ("_probe_tags", "_start_ollama", "_ensure_ollama", "_AUTOSTART_TS")}
        starts = []
        try:
            am._AUTOSTART_TS = 0.0
            am._probe_tags = lambda timeout=1.2: (False, OSError("connection refused"))
            am._start_ollama = lambda: (starts.append(1) or False)
            ok1, reason1, _ = am._ensure_ollama(autostart=True, poll_total=0.3)
            am._probe_tags = lambda timeout=1.2: (True, {"models": [{"name": "qwen3:4b"}]})
            ok2, reason2, _ = am._ensure_ollama(autostart=True, poll_total=0.3)
            pre_reason = am._pull_hint(am._model())
            am._ensure_ollama = lambda **kw: (False, pre_reason, None)
            tmp = ROOT / "tmp" / ("v12_aimd_msg_" + uuid.uuid4().hex[:6])
            tmp.mkdir(parents=True, exist_ok=True)
            try:
                job = Job(src=str(ROOT / "samples" / "basic" / "图1.png"), target="ai_md", output_dir=str(tmp / "o"))
                ctx = JobContext(job, tmp / "s", threading.Event(), log=lambda m: None, progress=lambda v: None, config={})
                raised = ""
                try:
                    am.AIMarkdownEngine().convert(job, ctx)
                except ConversionError as exc:
                    raised = str(exc)
            finally:
                shutil.rmtree(tmp, ignore_errors=True)
            checks = {
                "服务未运行自动启动尝试": (not ok1) and bool(starts) and "ollama serve" in reason1 and "ollama pull qwen3-vl:4b-instruct" in reason1,
                "模型缺失提示pull": (not ok2) and "ollama pull qwen3-vl:4b-instruct" in reason2,
                "转换前预检抛中文错误": "ollama pull qwen3-vl:4b-instruct" in raised and "3.3 GB" in raised,
            }
            record("T25", name, all(checks.values()), f"{checks}; reason1={reason1[:120]}; reason2={reason2[:120]}; raised={raised[:140]}")
        finally:
            for k, v in saved.items():
                setattr(am, k, v)
    except Exception as exc:
        record("T25", name, False, f"{type(exc).__name__}: {exc}")


def t26():
    name = "配置/UI 文案：DEFAULTS 兼容 ollama_url/ollama_model、ai_enabled 仍 False、设置页 AI 区/启动日志/隐私标签"
    try:
        import inspect
        from core import config as cfgmod
        import ui.settings_dialog as sd
        import ui.main_window as mw

        cfg_ok = all(k in cfgmod.DEFAULTS for k in ("ollama_url", "ollama_model")) and cfgmod.DEFAULTS.get("ollama_url") == "" and cfgmod.DEFAULTS.get("ollama_model") == "" and cfgmod.DEFAULTS.get("ai_enabled") is False
        loaded = cfgmod.load()
        ai_off_ok = loaded.get("ai_enabled") is False
        build_src = inspect.getsource(sd.SettingsDialog._build)
        save_src = inspect.getsource(sd.SettingsDialog._on_save)
        ui_ok = ("ollama_url_var" in build_src and "ollama_model_var" in build_src
                 and "本地 AI 整理" in build_src and "启用云端 AI 服务（未启用）" in build_src
                 and "grab_set" not in build_src)
        save_ok = ("ollama_url=self.ollama_url_var" in save_src and "ollama_model=self.ollama_model_var" in save_src
                   and "ai_enabled=False" in save_src)
        mw_src = inspect.getsource(mw)
        text_ok = ("本地 AI 整理已启用" in mw.PRIVACY_TEXT and "AI 未启用" not in mw.PRIVACY_TEXT
                   and "本地 AI 整理已启用（纯本机 Ollama" in mw_src and "AI 未启用" not in mw_src)
        order_src = inspect.getsource(mw.MainWindow._refresh_targets)
        order_ok = "chosen, merge = common[0], False" in order_src
        checks = {"DEFAULTS": cfg_ok, "ai_enabled仍False": ai_off_ok, "设置页字段/文案": ui_ok, "保存写入AI键": save_ok,
                  "隐私/启动文案": text_ok, "默认取排序首位": order_ok}
        record("T26", name, all(checks.values()), f"{checks}; defaults_ai_enabled={cfgmod.DEFAULTS.get('ai_enabled')}; real_ai_enabled={loaded.get('ai_enabled')}")
    except Exception as exc:
        record("T26", name, False, f"{type(exc).__name__}: {exc}")


def t27():
    """可选真模型验证（默认不跑）：设置环境变量 FMT_AI_MD_REAL_TEST=1 后才执行。"""
    if os.environ.get("FMT_AI_MD_REAL_TEST", "").strip() != "1":
        return
    name = "可选真模型（FMT_AI_MD_REAL_TEST=1）：真实 Runner 对 GitHub 截图 ai_md → 结构化 Markdown"
    try:
        from core.job import Job
        from core.runner import ConversionRunner
        import engines.ai_md_engine as am
        ok, reason, _ = am._ensure_ollama(autostart=True, poll_total=8.0)
        if not ok:
            record("T27", name, False, f"Ollama/模型不可用：{reason}")
            return
        tmp = ROOT / "tmp" / ("v12_aimd_real_" + uuid.uuid4().hex[:6])
        outdir = tmp / "out"; outdir.mkdir(parents=True, exist_ok=True)
        src = ROOT / "samples" / "issue_github_screenshot" / "屏幕截图 2026-12-28 173512.png"
        job = Job(src=str(src), target="ai_md", output_dir=str(outdir))
        logs = []
        runner = ConversionRunner(log_fn=lambda lv, msg: logs.append((lv, msg)))
        t0 = time.time()
        runner.start([job], "ai_md", merge=False)
        runner.join(600)
        elapsed = round(time.time() - t0, 1)
        text = Path(job.outputs[0]).read_text(encoding="utf-8") if job.outputs else ""
        checks = {"success": job.status == "success", "label": "AI 整理" in job.engine,
                  "结构": ("|" in text and "#" in text and ".gitignore" in text and "1.0k" in text),
                  "无误回退": "本地 AI 核验失败" not in text}
        record("T27", name, all(checks.values()), f"{checks}; status={job.status}; engine={job.engine}; elapsed={elapsed}s; chars={len(text)}; out={job.outputs[:1]}")
    except Exception as exc:
        record("T27", name, False, f"{type(exc).__name__}: {exc}")


def t28():
    name = "AI 去噪：空图片占位/页脚(日期/页码/短校名)/手机状态栏/重复行块被清，正文表格保留；图片源输出 ai_src 资产并回退也附图"
    try:
        from PIL import Image
        from core.job import Job
        from engines.base import JobContext, ConversionError
        import engines.ai_md_engine as am

        # 1) 纯函数：直接验证清理规则
        raw = "\n".join([
            "16:47", "5G", "41%",
            "# 1.树与生成树",
            "## 最小生成树",
            "对无向图的每一条边e附加一个实数w(e)，称作边e的权。",
            "左侧图为带权无向图，边标注权重。图中可见“避霉大学”字样及日期“2026年11月18日星期三”，页码“22”。",
            "截图顶部状态栏显示时间“16:47”，网络信息“5G”，电量“41%”。",
            "重复行", "重复行",
            "重复块A", "", "重复块A", "",
            "| 名称 | 值 |", "|---|---|", "| 甲 | 1 |",
            "## 图例",
            "![图示](#)",
            "![空图]()",
            "2026年11月18日星期三", "22", "避霉大学", "避霉大学", "",
        ])
        cleaned = am._clean_md_output(raw)
        pure_ok = (
            "![图示](#)" not in cleaned and "![空图]()" not in cleaned
            and "2026年11月18日" not in cleaned and "避霉大学" not in cleaned
            and "16:47" not in cleaned and "\n5G" not in cleaned and "41%" not in cleaned
            and "## 图例" not in cleaned
            and cleaned.count("重复行") == 1 and cleaned.count("重复块A") == 1
            and "# 1.树与生成树" in cleaned and "## 最小生成树" in cleaned
            and "对无向图的每一条边e附加一个实数w(e)" in cleaned
            and "左侧图为带权无向图" in cleaned and "状态栏" not in cleaned and "图中可见" not in cleaned
            and "| 名称 | 值 |" in cleaned and "| 甲 | 1 |" in cleaned
        )
        keep_valid = am._clean_md_output("# T\n\n![ok](ai_src_abc.jpg)\n")
        keep_valid_ok = "![ok](ai_src_abc.jpg)" in keep_valid
        body_safe = am._clean_md_output("# T\n\n第一段正文\n\n辽宁大学是一所大学\n\n最后正文\n")
        body_safe_ok = "第一段正文" in body_safe and "最后正文" in body_safe and "辽宁大学是一所大学" in body_safe
        # 中间表格里的孤立数字/日期样式不能被误删
        mid_table = am._clean_md_output("# T\n\n| 项目 | 日期 |\n|---|---|\n| 甲 | 22 |\n| 乙 | 2026年11月18日星期三 |\n\n正文结尾。\n")
        mid_ok = "| 甲 | 22 |" in mid_table and "| 乙 | 2026年11月18日星期三 |" in mid_table

        # 2) 图片源：mock AI 返回带空占位+页脚+重复的内容 → 引擎输出 md+资产
        tmp = ROOT / "tmp" / ("v12_aimd_fig_" + uuid.uuid4().hex[:6])
        tmp.mkdir(parents=True, exist_ok=True)
        img = tmp / "shot.png"
        Image.new("RGB", (160, 100), "white").save(img)

        def fake_ensure(**kw):
            return True, "", {"models": [{"name": "qwen3-vl:4b-instruct"}]}

        def fake_ocr(rapid, ctx_, image, label, started, state):
            return "OCR 参考：树与生成树 最小生成树"

        def fake_http(url, payload=None, timeout=5.0):
            return 200, {"message": {"content": raw}}

        restore = _aimd_patches(am, _ensure_ollama=fake_ensure, _ocr_reference=fake_ocr, _http_json=fake_http)
        try:
            scratch = tmp / "s1"; scratch.mkdir()
            job = Job(src=str(img), target="ai_md", output_dir=str(tmp / "out"))
            logs = []
            ctx = JobContext(job, scratch, threading.Event(), log=logs.append, progress=lambda v: None, config={})
            outs = am.AIMarkdownEngine().convert(job, ctx)
            text = Path(outs[0]).read_text(encoding="utf-8")
            assets = [Path(p) for p in outs[1:]]
            link = f"![原图]({assets[0].name})" if len(assets) == 1 else "![原图](缺失)"
            asset_ok = (len(assets) == 1 and assets[0].name.startswith("ai_src_") and assets[0].suffix == ".jpg"
                        and assets[0].exists() and assets[0].stat().st_size > 0)
            if asset_ok:
                with Image.open(assets[0]) as _im:
                    _im.verify()
            scratch_temps = [p.name for p in scratch.iterdir() if p.name.startswith("tmp_") or p.name.startswith("_")]
            img_checks = {
                "md排第一": Path(outs[0]).suffix == ".md",
                "图片资产真实可打开": asset_ok,
                "md引用资产": link in text and text.rstrip().endswith(link) and "## 原图" in text,
                "输出文本无空占位/页脚": all(k not in text for k in ("![图示](#)", "![空图]()", "2026年11月18日", "避霉大学")),
                "输出文本无重复": text.count("重复行") == 1 and text.count("重复块A") == 1,
                "正文表格保留": "对无向图的每一条边e附加一个实数w(e)" in text and "| 甲 | 1 |" in text,
                "scratch无临时残图": not scratch_temps,
            }
            # 3) AI 失败回退也附原图资产
            def fail_http(url, payload=None, timeout=5.0):
                raise ConversionError("本地 AI 请求超时（180 秒）：mock")
            am._http_json = fail_http
            scratch2 = tmp / "s2"; scratch2.mkdir()
            job2 = Job(src=str(img), target="ai_md", output_dir=str(tmp / "out2"))
            ctx2 = JobContext(job2, scratch2, threading.Event(), log=lambda m: None, progress=lambda v: None, config={})
            outs2 = am.AIMarkdownEngine().convert(job2, ctx2)
            text2 = Path(outs2[0]).read_text(encoding="utf-8")
            fb_assets = [Path(p) for p in outs2[1:]]
            fb_ok = (len(fb_assets) == 1 and fb_assets[0].exists() and fb_assets[0].name.startswith("ai_src_")
                     and f"![原图]({fb_assets[0].name})" in text2 and "本地 AI 核验失败" in text2 and "OCR 参考" in text2)
            checks = {"纯函数清理": pure_ok, "有效本地图保留": keep_valid_ok, "正文中间不被误删": body_safe_ok, "表格中间噪声不误删": mid_ok}
            checks.update(img_checks)
            checks["回退也附原图"] = fb_ok
            record("T28", name, all(checks.values()), f"{checks}; chars={len(text)}; outs={[Path(p).name for p in outs]}; cleaned_head={cleaned[:60]!r}")
        finally:
            restore()
            shutil.rmtree(tmp, ignore_errors=True)
    except Exception as exc:
        record("T28", name, False, f"{type(exc).__name__}: {exc}")


def t29():
    name = "Obsidian：复制 .md 时同任务图片资产随库复制（含 Runner 加 (1) 时还原基础名），库内 md 链接有效"
    try:
        from PIL import Image
        from core.runner import ConversionRunner
        tmp = ROOT / "tmp" / ("v12_obs_fig_" + uuid.uuid4().hex[:6])
        tmp.mkdir(parents=True, exist_ok=True)
        md = tmp / "x.md"
        md.write_text("# T\n\n![原图](ai_src_deadbeef.jpg)\n\n![第 1 页](ai_page_1_cafe1234.jpg)\n", encoding="utf-8")
        a1 = tmp / "ai_src_deadbeef.jpg"
        a2 = tmp / "ai_src_deadbeef (1).jpg"
        Image.new("RGB", (20, 10), "red").save(a1, "JPEG")
        Image.new("RGB", (20, 10), "red").save(a2, "JPEG")
        vault1 = tmp / "vault1"; (vault1 / "格式转换").mkdir(parents=True)
        vault2 = tmp / "vault2"; (vault2 / "格式转换").mkdir(parents=True)
        logs = []
        r = ConversionRunner(log_fn=lambda lv, msg: logs.append((lv, msg)))
        r._config = {"obsidian_enabled": True, "obsidian_vault_dir": str(vault1), "obsidian_subdir": "格式转换"}
        copied = r._post_obsidian([md, a1])
        vmd = vault1 / "格式转换" / "x.md"
        va = vault1 / "格式转换" / "ai_src_deadbeef.jpg"
        ok1 = (len(copied) == 1 and vmd.exists() and va.exists() and va.read_bytes() == a1.read_bytes()
               and "![原图](ai_src_deadbeef.jpg)" in vmd.read_text(encoding="utf-8"))
        r._config = {"obsidian_enabled": True, "obsidian_vault_dir": str(vault2), "obsidian_subdir": "格式转换"}
        copied2 = r._post_obsidian([md, a2])
        va2 = vault2 / "格式转换" / "ai_src_deadbeef.jpg"
        ok2 = len(copied2) == 1 and va2.exists() and va2.read_bytes() == a2.read_bytes()
        record("T29", name, ok1 and ok2, f"首次复制={ok1}; (1)资产还原基础名={ok2}; copied={[Path(c).name for c in copied]}; logs={len(logs)}")
        shutil.rmtree(tmp, ignore_errors=True)
    except Exception as exc:
        record("T29", name, False, f"{type(exc).__name__}: {exc}")


def t30():
    name = "Runner 落盘：md 排第一 + 图片资产随后；同内容重复转换资产被加 (1) 时 md 相对链接仍指向存在的同内容文件"
    try:
        from PIL import Image
        from core import registry
        from core.job import Job
        from core.runner import ConversionRunner
        tmp = ROOT / "tmp" / ("v12_runner_fig_" + uuid.uuid4().hex[:6])
        (tmp / "out").mkdir(parents=True, exist_ok=True)
        src = tmp / "pic.png"
        Image.new("RGB", (30, 20), "white").save(src)
        link = "ai_src_abcd1234.jpg"

        class _FakeEngine:
            id = "ai_md"; name = "FakeAI"; priority = 1
            def convert(self, job, ctx):
                md = ctx.scratch_dir / "same.md"
                md.write_text("# 标题\n\n正文\n\n![原图](" + link + ")\n", encoding="utf-8")
                img = ctx.scratch_dir / link
                Image.new("RGB", (30, 20), "blue").save(img, "JPEG")
                return [md, img]

        orig_engines_for = registry.engines_for
        try:
            registry.engines_for = lambda *a, **k: [_FakeEngine()]
            jobs = []
            for _ in range(2):
                job = Job(src=str(src), target="ai_md", output_dir=str(tmp / "out"))
                r = ConversionRunner(log_fn=lambda lv, msg: None)
                r.start([job], "ai_md", merge=False)
                r.join(60)
                jobs.append(job)
        finally:
            registry.engines_for = orig_engines_for
        checks = {}
        checks["两次都成功"] = all(j.status == "success" for j in jobs)
        checks["md排第一"] = all(len(j.outputs) == 2 and j.outputs[0].lower().endswith(".md") for j in jobs)
        outs0 = [Path(x) for x in jobs[0].outputs]
        outs1 = [Path(x) for x in jobs[1].outputs]
        checks["首次资产名"] = len(outs0) == 2 and outs0[1].name == link
        checks["重复资产加(1)"] = len(outs1) == 2 and outs1[1].name == "ai_src_abcd1234 (1).jpg"
        target0 = outs0[0].parent / link
        target1 = outs1[0].parent / link
        checks["md链接指向存在文件"] = target0.exists() and target1.exists() and target0.stat().st_size > 0
        checks["两次资产内容一致"] = len(outs0) == 2 and len(outs1) == 2 and outs0[1].read_bytes() == outs1[1].read_bytes()
        checks["md内容引用基础名"] = all(f"![原图]({link})" in Path(j.outputs[0]).read_text(encoding="utf-8") for j in jobs)
        record("T30", name, all(checks.values()), f"{checks}; run1={[p.name for p in outs0]}; run2={[p.name for p in outs1]}")
        shutil.rmtree(tmp, ignore_errors=True)
    except Exception as exc:
        record("T30", name, False, f"{type(exc).__name__}: {exc}")


def main():
    t0 = time.time()
    for fn in (t1, t4, t5, t6, t7, t8, t9, t10, t11, t12, t13, t14, t15, t16, t17, t18, t19, t20, t21, t22, t23, t24, t25, t26, t27, t28, t29, t30):
        try:
            fn()
        except Exception as exc:
            record("ERR", getattr(fn, "__name__", "?"), False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=2)}")
    total = len(RESULTS); p = sum(1 for r in RESULTS if r["status"] == "PASS"); f = sum(1 for r in RESULTS if r["status"] == "FAIL"); s = sum(1 for r in RESULTS if r["status"] == "SKIP")
    lines = ["# B2+ 格式转换工具 · v1.2 离线回归记录", "",
             f"> 自动生成：{datetime.now().astimezone().isoformat(timespec='seconds')}｜脚本：`app/tests/run_tests_v12.py`｜用时：{round(time.time()-t0,1)}s｜退出码：{0 if f == 0 else 1}", "",
             "| 用例 | 结果 | 详情 |", "|---|---|---|"]
    for r in RESULTS:
        lines.append(f"| {r['id']} {r['name']} | {r['status']} | {r['detail'].replace('|', '\\|').replace(chr(10), ' ')} |")
    lines += ["", f"**合计：{total} 项，PASS {p} / FAIL {f} / SKIP {s}**", ""]
    (APP / "tests" / "验收记录_v12.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    (APP / "tests" / "验收记录_v12.json").write_text(json.dumps({"total": total, "PASS": p, "FAIL": f, "SKIP": s, "results": RESULTS}, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"TOTAL {total}: PASS {p} | FAIL {f} | SKIP {s} | time {round(time.time()-t0,1)}s")
    return 0 if f == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
