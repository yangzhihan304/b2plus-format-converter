"""本地 AI 整理（v1.3+ 本地 AI 整理 / 先引擎后核验）：图片/截图、扫描 PDF → 结构化 Markdown + 图片资产。

流程（固定「先引擎再核验」）：
- 图片（png/jpg/jpeg/bmp/tif/tiff/webp）：先用 RapidOCR 识别出参考文本（复用
  ``rapidocr_engine`` 的 worker 子进程），再把 **原图 + 参考文本** 发给本机 Ollama
  ``/api/chat``（默认模型 ``qwen3-vl:4b-instruct``，纯本机 127.0.0.1:11434，不联网）。
- PDF：逐页用 PyMuPDF 取文本层作参考；该页文本过少/为空（扫描页）时按 ~170 DPI 渲染
  PNG 并先跑 RapidOCR 得到参考文本；随后每页把 **该页渲染图 + 参考文本** 发给本地模型。
  多页合并为一个 Markdown：``# 文档名`` + 每页 ``## 第 N 页``。
- 模型只在 prompt 中被告知：参考文本可能含 OCR 错字/噪声/丢失表格结构，仅用于核对字符，
  版式、阅读顺序、标题层级、表格行列一律以图片为准；只输出 Markdown、不要代码围栏、不解释、
  不编造、不确定标 ⚠。
- **图片真正进 Markdown（v1.3.1）**：图片源会把归一化后的源图另存为 JPEG 资产
  ``ai_src_<sha256前8位>.jpg``，在 Markdown 末尾加 ``## 原图`` + ``![原图](ai_src_xxxx.jpg)``；
  PDF 逐页另存约 140 DPI JPEG 资产 ``ai_page_<页号>_<sha256前8位>.jpg``，在该页 Markdown
  末尾加 ``![第 N 页](ai_page_N_xxxx.jpg)``（文本页也输出页面图）。引擎 ``convert()`` 返回
  ``[md, 图片1, 图片2, ...]``，md 永远排第一；Runner 按列表逐个 ``_install_output`` 落盘。
  资产名由内容 hash 决定：同内容重复转换时若被 Runner 加 `` (1)``，md 链接仍指向原基础名
  的**同内容**旧文件（能正常显示）；两个页面图内容完全相同也会共用同一基础名（显示同一页，
  内容一致）。若输出目录已有同名但**不同内容**的文件（8 位 hash 碰撞或用户文件恰好同名），
  链接会指到旧文件——概率极低，属已知局限。
- **去噪/去空占位**：``_clean_md_output`` 删除 ``![..](#)`` / ``![]()`` 等空图片占位；只在文档
  首尾连续区域清除页脚/页眉噪声（日期、孤立页码、≤8 字且以大学/学院结尾的短校名行、手机
  状态栏时间/5G/电量），不删正文/表格中间内容；压掉连续重复行与重复块（表格行不参与去重）；
  删除没有正文的尾部二级及以下空标题（如只剩空占位的 ``## 图例``）。

健壮性：
- 可用性（``available()``）以本机 Ollama 服务 + 模型 ``qwen3-vl:4b-instruct`` 为准；服务未运行时
  会尝试隐蔽启动 ``ollama serve`` 并短轮询 ``/api/tags``（总等待 ≤6 秒，避免卡住 UI）；
  失败/模型未下载返回可操作中文提示（如 ``ollama pull qwen3-vl:4b-instruct``）。
- 转换前预检 Ollama + 模型：不可用/未下载 → 中文 ConversionError（可操作）。
- 单页 AI 失败（HTTP 错误/超时/空内容/连接失败）→ 该页回退到引擎基础文本（RapidOCR 或
  PyMuPDF 文本层）并在日志写 WARN，任务仍 success，不丢已出结果；取消（CancelledError）
  直接向上抛出，绝不落入回退。
- 临时渲染图/压缩图只写在 ``ctx.scratch_dir``，用完即删；传给模型的图片超过 4 MB 或 TIFF/
  BMP/WEBP 等格式时用 Pillow 归一化为 PNG/JPEG（最长边 ≤2600），控制 base64 请求体大小。
- endpoint / model 可用环境变量 ``FMT_OLLAMA_URL`` / ``FMT_OLLAMA_MODEL`` 或 config.json 的
  ``ollama_url`` / ``ollama_model`` 覆盖；留空用默认值，不新增必填配置。

限制：不做聊天、不联网、不填 key；单页请求 HTTP 超时 180 秒覆盖冷启动（实测冷加载 ~24 秒）；
AI 整理结果可能仍有个别字符不确定（会标 ⚠），重要内容请对照原图核对。
"""
from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

from engines.base import (
    CREATE_NO_WINDOW,
    CancelledError,
    ConversionError,
    EngineAdapter,
    get_config,
    register,
)
from engines import rapidocr_engine as _ocr

DEFAULT_URL = "http://127.0.0.1:11434"
DEFAULT_MODEL = "qwen3-vl:4b-instruct"


def _default_ollama_exes() -> list[str]:
    """常见 Ollama 安装位置（按当前用户/系统环境变量推断，不写死用户名）。"""
    local = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    pf = os.environ.get("ProgramFiles") or r"C:\Program Files"
    pf86 = os.environ.get("ProgramFiles(x86)") or r"C:\Program Files (x86)"
    return [
        str(Path(local) / "Programs" / "Ollama" / "ollama.exe"),
        str(Path(pf) / "Ollama" / "ollama.exe"),
        str(Path(pf86) / "Ollama" / "ollama.exe"),
    ]

IMAGE_EXTS = ("png", "jpg", "jpeg", "bmp", "tif", "tiff", "webp")
DEFAULT_DPI = 170                 # 扫描页/文档页渲染 DPI（ctx.config["ai_pdf_dpi"] 可覆盖）
_TEXT_MIN_CHARS = 8               # PDF 文本层非空白字符少于此值（近乎空页）→ 视为扫描页，走 RapidOCR
_AI_TIMEOUT = 180.0               # 单页 HTTP 超时（秒），覆盖冷加载
_MAX_IMAGE_BYTES = 4 * 1024 * 1024
_MAX_IMAGE_SIDE = 2600
_AUTOSTART_COOLDOWN = 20.0
_PROBE_TIMEOUT = 1.2
_ASSET_DPI = 140                  # PDF 输出页面图 DPI（约 120–150，控制体积）
_ASSET_JPEG_QUALITY = 85
_IMAGE_ASSET_SUFFIXES = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif")

SYSTEM_PROMPT = (
    "你是严谨的视觉文档整理助手。只依据图片与用户提供的引擎参考文本整理，"
    "绝不猜测、不补全、不编造数字、文件名、链接或说明。"
    "只输出最终 Markdown 正文，不要用代码块围栏包裹，不要输出解释或前后缀。"
)

SCREENSHOT_PROMPT_TEMPLATE = """请把这张 Windows 屏幕截图 / 图片整理成结构化 Markdown（简体中文）。
用户提供了一份由{engine_name}从同一张图提取的参考文本。⚠ 该参考可能包含 OCR 错字、图标噪声（如 口 × 田 日 区 等孤立字符）、阅读顺序错乱或漏字。{page_note}

要求：
1. 只输出 Markdown 正文，不要代码块围栏，不要解释。
2. 严格基于图片中可见内容；OCR 参考只用于核对字符，版式、阅读顺序与可见原文以图片为准；看不清或不确定的字符标 ⚠；不得编造数字、文件名、提交说明、许可证、链接或截图中没有的条目。
3. 用标题层级表达页面结构：主标题为页面/仓库名（#）；页面是代码仓库时按“仓库概况 / 仓库文件 / 发布与软件包 / 编程语言”等板块分节（##）；其它页面按可见板块分节。
4. 仓库元数据（Stars、Forks、Watchers、默认分支与分支/标签数、Commits、许可证、主要语言、贡献者）整理为 Markdown 表格（表头：项目 | 内容）。
5. 页面中部的文件列表：把每个可见的文件名/目录名、最近一次提交说明、时间整理为 Markdown 表格（表头：名称 | 最近提交说明 | 时间）；提交说明按画面可见内容保留，被截断的用 … 结尾。
6. 顶部导航标签（如 代码、议题、拉取请求、Agents、Actions、项目、Security and quality、统计）整理为一个列表；忽略纯图标、窗口控制按钮等噪声；任务栏信息（时间、日期、天气、电量）可简要放一节或省略纯图标。
7. 去重与章节约束：页面是 GitHub 仓库截图时，只输出这些章节（按需）：仓库概况、仓库文件列表、发布与软件包、仓库描述、页面导航/任务栏说明；同一信息只输出一次（Stars/Forks/Watchers/许可证/语言/贡献者等不再在后续章节重复；不要再输出“项目详情”“项目版本”“语言统计”“其他信息”等额外章节）。输出完整后立即停止，不要重新开始或重复任何章节、条目或表格。
8. 简体中文；文件名、提交说明、英文术语保留画面原文。
9. 文件列表如被底部任务栏截断，注明“截图可见部分”。
10. 不要输出无法引用的图片占位或空链接（如 ![图示](#)、![]()）；图由系统在文末附加原图，正文用文字概括图示要点即可，不要编造图上没有的数字。

=== {engine_name} 参考文本（可能含错字/噪声，仅作字符核对）===
{reference}
=== 参考文本结束 ==="""

DOC_PROMPT_TEMPLATE = """请把这一页文档图片整理成结构化 Markdown（简体中文）。
用户提供了一份由{engine_name}从同一页提取的纯文本参考。⚠ 该参考已经丢失了表格网格线和标题层级：如果这一页是表格，参考文本里的数字与文字可能是按文本流平铺或错位的，绝不能照抄它的行结构；OCR 参考还可能含错字、图标噪声、漏字或阅读顺序错乱。{page_note}

要求：
1. 只输出 Markdown 正文，不要代码块围栏，不要解释。
2. 先独立看图片判断版式：有没有表格、标题层级、段落顺序；参考文本只用于核对字符，版式、阅读顺序、标题层级、表格行列一律以图片为准；两者冲突时以图片为准；看不清或不确定的字符标 ⚠；不得编造。
3. 用标题层级还原页面结构（主标题 #，小节 ## / ###）；正文按正确阅读顺序输出。
4. 若图片中有表格（可见的单元格边框/对齐列），必须用 Markdown 管道表格（表头行 + |---| 分隔行 + 数据行）严格按图片的行列还原；此时参考文本只用于核对每个单元格的字符，不得因为参考文本是平铺的就放弃表格。示意（仅示意格式，不要输出示例文字）：若参考文本平铺为「A B C D」而图片是 2 列表格，必须输出：
| A | B |
| --- | --- |
| C | D |
没有表格不要虚构表格。
5. 逐字保留标题、数字、英文、标点和正文措辞；忽略纯图标、窗口控制按钮等噪声。
6. 去重：同一内容只输出一次，不要重复任何章节、段落或表格；输出完整后立即停止。
7. 不要输出无法引用的图片占位或空链接（如 ![图示](#)、![]()）；页面图由系统在每页 Markdown 末尾附加，正文用文字概括图示要点即可，不要编造图上没有的数字。

=== {engine_name} 参考文本（已丢失表格/版式，仅作参考）===
{reference}
=== 参考文本结束 ==="""

_AUTOSTART_TS = 0.0


def _cfg() -> dict:
    try:
        return get_config() or {}
    except Exception:  # noqa: BLE001
        return {}


def _base_url() -> str:
    env = os.environ.get("FMT_OLLAMA_URL", "").strip()
    val = env or str(_cfg().get("ollama_url") or "").strip() or DEFAULT_URL
    return val.rstrip("/")


def _model() -> str:
    env = os.environ.get("FMT_OLLAMA_MODEL", "").strip()
    return env or str(_cfg().get("ollama_model") or "").strip() or DEFAULT_MODEL


def _ollama_exe():
    env = os.environ.get("OLLAMA_EXE", "").strip().strip('"')
    cands = [env]
    cfg = _cfg()
    ep = cfg.get("engine_paths") if isinstance(cfg.get("engine_paths"), dict) else {}
    cands.append(str(ep.get("ollama") or "").strip().strip('"'))
    cands.append(str(cfg.get("ollama_path") or "").strip().strip('"'))
    cands.extend(_default_ollama_exes())
    w = shutil.which("ollama")
    if w:
        cands.append(w)
    for c in cands:
        if c and Path(c).is_file():
            return c
    return None


def _short(value, limit: int = 240) -> str:
    text = str(value or "").replace("\r", " ").replace("\n", " ").strip()
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _unlink(path) -> None:
    try:
        if path:
            Path(path).unlink()
    except OSError:
        pass


def _warn(ctx, msg: str) -> None:
    """写 WARN 日志：UI 日志带 WARN 字样，应用日志文件用 WARN 级别。"""
    try:
        ctx.log("WARN：" + msg)
    except Exception:  # noqa: BLE001
        pass
    try:
        from core import logging_setup

        job = getattr(ctx, "job", None)
        logging_setup.write("WARN", f"[{getattr(job, 'name', '')}][AI 整理] {msg}")
    except Exception:  # noqa: BLE001
        pass


def _decode_body(resp) -> dict:
    raw = resp.read() if hasattr(resp, "read") else b"{}"
    if isinstance(raw, bytes):
        raw = raw.decode("utf-8", "replace")
    try:
        return json.loads(raw) if str(raw).strip() else {}
    except Exception:  # noqa: BLE001
        return {}


def _http_json(url: str, payload=None, timeout: float = 5.0) -> tuple[int, dict]:
    """POST/GET JSON；不经过系统代理（纯本机 loopback）。失败抛中文 ConversionError。"""
    data = None
    headers = {}
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method="POST" if data is not None else "GET")
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(req, timeout=timeout) as resp:
            return int(getattr(resp, "status", 200) or 200), _decode_body(resp)
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            body = exc.read().decode("utf-8", "replace")
            try:
                detail = str((json.loads(body) or {}).get("error", ""))
            except Exception:  # noqa: BLE001
                detail = body
        except Exception:  # noqa: BLE001
            pass
        hint = ""
        if exc.code == 404:
            hint = f"（模型可能未下载：请在终端运行 ollama pull {_model()}）"
        raise ConversionError(
            f"本地 AI 服务返回 HTTP {exc.code}{hint}：{_short(detail or exc.reason, 300)}"
        ) from exc
    except (socket.timeout, TimeoutError) as exc:
        raise ConversionError(f"本地 AI 请求超时（{int(timeout)} 秒）：{_short(exc, 160)}") from exc
    except urllib.error.URLError as exc:
        reason = getattr(exc, "reason", exc)
        if isinstance(reason, (socket.timeout, TimeoutError)):
            raise ConversionError(f"本地 AI 请求超时（{int(timeout)} 秒）：{_short(reason, 160)}") from exc
        raise ConversionError(
            f"无法连接本地 AI 服务（{_short(url, 120)}）：{_short(reason, 200)}。"
            "请确认 Ollama 正在运行（命令行执行 ollama serve）。"
        ) from exc
    except OSError as exc:
        raise ConversionError(
            f"无法连接本地 AI 服务（{_short(url, 120)}）：{_short(exc, 200)}。"
            "请确认 Ollama 正在运行（命令行执行 ollama serve）。"
        ) from exc


def _probe_tags(timeout: float = _PROBE_TIMEOUT):
    """返回 (ok, tags或异常)；不抛异常。"""
    try:
        _st, tags = _http_json(_base_url() + "/api/tags", timeout=timeout)
        return True, tags
    except Exception as exc:  # noqa: BLE001
        return False, exc


def _model_present(tags: dict, model: str) -> bool:
    target = (model or "").strip()
    for item in (tags or {}).get("models", []) or []:
        name = str(item.get("name") or item.get("model") or "").strip()
        if not name:
            continue
        if name == target or name.removesuffix(":latest") == target or name == target + ":latest":
            return True
    return False


def _pull_hint(model: str) -> str:
    return (
        f"本地 AI 模型未下载：请在命令行运行 ollama pull {model}（约 3.3 GB，需联网一次），"
        "下载完成后重试；也可在 设置 → AI 服务 中确认模型名。"
    )


def _unreachable_hint() -> str:
    return (
        "本地 AI 服务（Ollama）未运行，且自动启动失败：请先手动运行 ollama serve"
        "（或确认已安装 Ollama：https://ollama.com/download），"
        f"再确认模型已下载：ollama pull {_model()}。"
    )


def _start_ollama() -> bool:
    """尝试隐藏启动 ollama serve；不等待（由调用方轮询 /api/tags）。"""
    if os.environ.get("FMT_AI_MD_NO_AUTOSTART", "").strip() in ("1", "true", "yes"):
        return False
    exe = _ollama_exe()
    if not exe:
        return False
    kwargs = {}
    if sys.platform == "win32":
        kwargs["creationflags"] = CREATE_NO_WINDOW
    try:
        subprocess.Popen(
            [exe, "serve"],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            close_fds=True,
            **kwargs,
        )
        return True
    except Exception:  # noqa: BLE001
        return False


def _ensure_ollama(autostart: bool = True, poll_total: float = 6.0):
    """返回 (ok, 可操作中文原因, tags)。服务未运行时可隐藏启动并短轮询。"""
    global _AUTOSTART_TS
    ok, data = _probe_tags()
    if not ok and autostart:
        now = time.monotonic()
        if now - _AUTOSTART_TS > _AUTOSTART_COOLDOWN:
            _AUTOSTART_TS = now
            if _start_ollama():
                deadline = time.monotonic() + max(0.0, poll_total)
                while time.monotonic() < deadline:
                    time.sleep(0.4)
                    ok, data = _probe_tags()
                    if ok:
                        break
        else:
            ok, data = _probe_tags()
    if not ok:
        return False, _unreachable_hint(), None
    model = _model()
    if not _model_present(data, model):
        return False, _pull_hint(model), data
    return True, "", data


def build_user_prompt(reference: str, engine_name: str = "RapidOCR", kind: str = "屏幕截图/图片",
                      page_note: str = "") -> str:
    ref = str(reference or "").strip() or "（引擎未识别到文字）"
    if "截" in str(kind) or "图片" in str(kind):
        template = SCREENSHOT_PROMPT_TEMPLATE
    else:
        template = DOC_PROMPT_TEMPLATE
    return template.format(engine_name=engine_name, reference=ref, page_note=page_note)


def _clean_ai_content(raw: str) -> str:
    text = str(raw or "").strip()
    if "<think>" in text:
        if "</think>" in text:
            text = text.split("</think>", 1)[1].strip()
        else:
            text = text.replace("<think>", "").strip()
    if text.startswith("```") and text.rstrip().endswith("```") and text.count("```") >= 2:
        lines = text.splitlines()
        if lines and lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        text = "\n".join(lines).strip()
    return text


# ---------- Markdown 去噪纯函数（便于单测） ----------
_EMPTY_IMG_RE = re.compile(r"!\[[^\]]*\]\(([^)\n]*)\)")
_HEADING_RE = re.compile(r"^(#{1,6})\s+")
_DATE_CN_RE = re.compile(r"^\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日\s*(?:星期[一二三四五六日天])?$")
_DATE_NUM_RE = re.compile(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\s*(?:星期[一二三四五六日天])?$")
_PAGE_NO_RE = re.compile(r"^(?:[-—–·•]\s*)?\d{1,4}(?:\s*[-—–·•])?$|^第\s*\d+\s*页(?:\s*/\s*共?\s*\d+\s*页)?$")
_SCHOOL_RE = re.compile(r"^[\u4e00-\u9fffA-Za-z]{2,6}(?:大学|学院)$")
_STATUS_RE = re.compile(r"^(?:(?:\d{1,2}:\d{2}|[2345]G|Wi-?Fi|\d{1,3}%|LTE)[\s|·•,，/]*)+$", re.I)
_DATE_EMBED_RE = re.compile(r"\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}")
_SCHOOL_INLINE_RE = re.compile(r"[\u4e00-\u9fff]{2,6}(?:大学|学院)")
_SENT_SPLIT_RE = re.compile(r"(?<=[。！？!?；;])")
_CHROME_CUES = ("页码", "页脚", "页眉", "状态栏", "字样", "截图", "图中可见", "标注", "显示")
_STATUS_CUES = ("状态栏", "电量", "信号", "网络信息", "截图顶部", "顶部状态栏", "手机状态栏", "系统状态栏")


def _is_empty_image_target(target: str) -> bool:
    t = str(target or "").strip()
    return (not t) or t in ("#", '""', "''") or t.startswith("#")


def _remove_empty_image_placeholders(text: str) -> str:
    """删除 target 为空 / '#' / 锚点的图片占位（如 ![图示](#)、![]()）；保留有效本地图片链接。"""
    return _EMPTY_IMG_RE.sub(lambda m: "" if _is_empty_image_target(m.group(1)) else m.group(0), str(text or ""))


def _chrome_text(line: str) -> str:
    s = str(line or "").strip().replace("\u200b", "").strip()
    s = re.sub(r"^>\s*", "", s)
    s = re.sub(r"^[-*+]\s+", "", s)
    s = s.strip("*_` ").strip()
    return s


def _is_chrome_line(line: str) -> bool:
    """页脚/页眉噪声判定：日期、孤立页码、短校名、手机状态栏时间/信号/电量。不匹配普通正文/表格。"""
    s = _chrome_text(line)
    if not s or s.startswith("|") or s.startswith("#"):
        return False
    if len(s) > 40:
        return False
    if _DATE_CN_RE.match(s) or _DATE_NUM_RE.match(s) or _PAGE_NO_RE.match(s) or _SCHOOL_RE.match(s):
        return True
    if _STATUS_RE.fullmatch(s):
        return True
    return False


def _is_chrome_sentence(sentence: str) -> bool:
    """正文句子里的页脚/状态栏描述（AI 偶发把噪声写进说明文字）：仅在带明显 chrome 线索时删，避免误删正文。"""
    q = str(sentence or "").strip()
    if not q:
        return False
    # 日期 + 页码/字样/截图/标注等线索（如“图中可见‘XX大学’字样及日期 2026年11月18日星期三，页码 22。”）
    if _DATE_EMBED_RE.search(q) and any(c in q for c in _CHROME_CUES):
        return True
    # 校名 + 字样/校名/水印/页脚/页眉/logo/图标
    if _SCHOOL_INLINE_RE.search(q) and any(c in q for c in ("字样", "校名", "水印", "页脚", "页眉", "logo", "Logo", "图标")):
        return True
    # 状态栏描述 + 时间/电量/信号/网络标识
    if any(c in q for c in _STATUS_CUES):
        if (re.search(r"\d{1,2}:\d{2}", q) or re.search(r"\d{1,3}\s*%", q)
                or re.search(r"[2345]G(?![A-Za-z0-9])", q) or "KB/s" in q or "kb/s" in q):
            return True
    return False


def _remove_chrome_sentences(text: str) -> str:
    """按句子清除嵌入正文的页脚/手机状态栏描述（表格行不动；保留其余正文句子）。"""
    out = []
    for line in str(text or "").split("\n"):
        if line.lstrip().startswith("|"):
            out.append(line)
            continue
        parts = _SENT_SPLIT_RE.split(line)
        kept = [p for p in parts if p and not _is_chrome_sentence(p)]
        new_line = "".join(kept).strip()
        if new_line:
            out.append(new_line)
        elif not line.strip():
            out.append("")
    return "\n".join(out)


def _strip_page_chrome(lines: list) -> list:
    """只清除文档**首尾连续出现**的页脚/页眉噪声块，正文/表格中间内容一律不动。"""
    lines = list(lines)
    start = 0
    end = len(lines)
    while start < end:
        if not lines[start].strip() or _is_chrome_line(lines[start]):
            start += 1
            continue
        break
    while end > start:
        if not lines[end - 1].strip() or _is_chrome_line(lines[end - 1]):
            end -= 1
            continue
        break
    return lines[start:end]


def _collapse_duplicates(lines: list) -> list:
    """压掉连续重复行/重复块（模型偶发重复）；以 | 开头的表格行不参与去重，避免误删合法同值行。"""
    out = []
    for raw in lines:
        ln = str(raw).rstrip()
        if not ln.strip():
            if not out or not out[-1].strip():
                continue
            out.append("")
            continue
        is_table = ln.lstrip().startswith("|")
        k = len(out) - 1
        while k >= 0 and not out[k].strip():
            k -= 1
        if k >= 0 and not is_table and out[k].strip() == ln.strip():
            while out and not out[-1].strip():
                out.pop()
            continue
        out.append(ln)
    text = "\n".join(out).strip("\n")
    for _ in range(4):
        blocks = re.split(r"\n\s*\n", text)
        new = []
        for b in blocks:
            b = b.strip("\n")
            if not b.strip():
                continue
            is_table_block = all(x.lstrip().startswith("|") for x in b.splitlines() if x.strip())
            if new and not is_table_block and new[-1].strip() == b.strip():
                continue
            new.append(b)
        new_text = "\n\n".join(new)
        if new_text == text:
            break
        text = new_text
    out2 = []
    for ln in text.split("\n"):
        is_table = ln.lstrip().startswith("|")
        if not ln.strip():
            if not out2 or not out2[-1].strip():
                continue
            out2.append("")
            continue
        k = len(out2) - 1
        while k >= 0 and not out2[k].strip():
            k -= 1
        if k >= 0 and not is_table and out2[k].strip() == ln.strip():
            while out2 and not out2[-1].strip():
                out2.pop()
            continue
        out2.append(ln)
    return out2


def _drop_empty_headings(lines: list) -> list:
    """删除没有正文的二~六级标题（如占位符被删后只剩空的 '## 图例'）；一级标题保留（文档主标题常见）。"""
    lines = list(lines)
    changed = True
    while changed:
        changed = False
        i = 0
        while i < len(lines):
            m = _HEADING_RE.match(lines[i].strip())
            if m and len(m.group(1)) >= 2:
                j = i + 1
                while j < len(lines) and not lines[j].strip():
                    j += 1
                if j >= len(lines) or _HEADING_RE.match(lines[j].strip()):
                    del lines[i]
                    changed = True
                    continue
            i += 1
    return lines


def _clean_md_output(text: str) -> str:
    """AI 输出后处理：去空图片占位 → 去连续重复 → 仅首尾清页脚/页眉噪声 → 删除尾部空小节 → 修剪空白。"""
    t = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    t = _remove_empty_image_placeholders(t)
    t = _remove_chrome_sentences(t)
    lines = _collapse_duplicates(t.split("\n"))
    lines = _strip_page_chrome(lines)
    lines = _collapse_duplicates(lines)
    lines = _drop_empty_headings(lines)
    lines = _strip_page_chrome(lines)
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines).strip()


def _call_ollama(image_bytes: bytes, reference: str, engine_name: str, num_predict: int,
                 kind: str = "屏幕截图/图片", page_note: str = "") -> str:
    """发送原图 + 参考文本；返回清理后的 Markdown 正文（失败抛中文 ConversionError）。"""
    model = _model()
    prompt = build_user_prompt(reference, engine_name, kind, page_note)
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": prompt, "images": [base64.b64encode(image_bytes).decode("ascii")]},
        ],
        "stream": False,
        "options": {
            "temperature": 0.0,
            "top_p": 0.9,
            "num_ctx": 16384,
            "num_predict": int(num_predict),
            "repeat_penalty": 1.05,
            "seed": 42,
        },
        "keep_alive": "30m",
    }
    _st, resp = _http_json(_base_url() + "/api/chat", payload, timeout=_AI_TIMEOUT)
    content = _clean_ai_content(((resp or {}).get("message") or {}).get("content", ""))
    content = _clean_md_output(content)
    if not content:
        raise ConversionError("本地 AI 返回空内容（可能模型异常或上下文不足）")
    return content


def _prepare_image_for_ai(ctx, path: Path, tag: str = ""):
    """把图片准备成可送模型的 bytes：PNG/JPEG 且 ≤4MB 直接用；其余用 Pillow 归一化/缩小。

    返回 (image_bytes, temp_path_or_None)；temp_path 由调用方删除。
    """
    path = Path(path)
    try:
        raw = path.read_bytes()
    except OSError as exc:
        raise ConversionError(f"读取图片失败（{path.name}）：{exc}")
    ext = path.suffix.lower()
    if ext in (".png", ".jpg", ".jpeg") and len(raw) <= _MAX_IMAGE_BYTES:
        return raw, None
    try:
        from PIL import Image
    except Exception:  # noqa: BLE001
        if len(raw) <= _MAX_IMAGE_BYTES:
            return raw, None
        raise ConversionError(
            f"图片过大（{len(raw) / 1048576:.1f} MB，{path.name}）且缺少 Pillow，无法压缩后送本地 AI；请先缩小图片。"
        )
    tmp = None
    try:
        with Image.open(path) as im:
            try:
                im.seek(0)   # 多帧 TIFF 只取首帧
            except Exception:  # noqa: BLE001
                pass
            im.load()
            if im.mode in ("RGBA", "LA", "P"):
                rgba = im.convert("RGBA")
                bg = Image.new("RGB", rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[-1])
                out = bg
            else:
                out = im.convert("RGB")
            w, h = out.size
            longest = max(w, h)
            if longest > _MAX_IMAGE_SIDE:
                scale = float(_MAX_IMAGE_SIDE) / float(longest)
                out = out.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.LANCZOS)
        tmp = ctx.unique_temp("png", f"_ai_img{tag}")
        out.save(tmp, format="PNG", optimize=True)
        data = tmp.read_bytes()
        if len(data) > _MAX_IMAGE_BYTES:
            _unlink(tmp)
            tmp = ctx.unique_temp("jpg", f"_ai_img{tag}")
            out.save(tmp, format="JPEG", quality=88, optimize=True)
            data = tmp.read_bytes()
        if len(data) > _MAX_IMAGE_BYTES:
            raise ConversionError(
                f"图片压缩后仍超过 {_MAX_IMAGE_BYTES // 1048576} MB（{path.name}），无法送本地 AI。"
            )
        return data, tmp
    except ConversionError:
        _unlink(tmp)
        raise
    except Exception as exc:  # noqa: BLE001
        _unlink(tmp)
        raise ConversionError(f"图片预处理失败（{path.name}）：{_short(exc, 200)}")


def _write_asset(ctx, data: bytes, prefix: str, page_no: int = None, ext: str = ".jpg"):
    """把资产字节写到 scratch，文件名 = 前缀_<页号可选>_<sha256前8位>.<ext>（最终输出名即此名）。"""
    digest = hashlib.sha256(data).hexdigest()[:8]
    if page_no is None:
        name = f"ai_src_{digest}{ext}"
    else:
        name = f"ai_page_{int(page_no)}_{digest}{ext}"
    path = Path(ctx.scratch_dir) / name
    path.write_bytes(data)
    return path, name


def _make_image_asset(ctx, src: Path):
    """图片源：把归一化后的源图另存为 JPEG 资产（最长边 ≤2600，白底，质量 90）；返回 (path, name)。"""
    src = Path(src)
    try:
        from PIL import Image
    except Exception:  # noqa: BLE001  Pillow 缺失时退回原始字节（扩展名按源格式）
        raw = src.read_bytes()
        ext = src.suffix.lower() or ".jpg"
        return _write_asset(ctx, raw, "ai_src", None, ext)
    try:
        with Image.open(src) as im:
            try:
                im.seek(0)   # 多帧 TIFF 只取首帧
            except Exception:  # noqa: BLE001
                pass
            im.load()
            if im.mode in ("RGBA", "LA", "P"):
                rgba = im.convert("RGBA")
                bg = Image.new("RGB", rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[-1])
                out = bg
            else:
                out = im.convert("RGB")
            w, h = out.size
            longest = max(w, h)
            if longest > _MAX_IMAGE_SIDE:
                scale = float(_MAX_IMAGE_SIDE) / float(longest)
                out = out.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.LANCZOS)
            buf = io.BytesIO()
            out.save(buf, format="JPEG", quality=90, optimize=True)
            data = buf.getvalue()
        return _write_asset(ctx, data, "ai_src", None, ".jpg")
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(f"生成原图资产失败（{src.name}）：{_short(exc, 200)}")


def _make_page_asset(ctx, page, page_no: int):
    """PDF 页面：按 ~140 DPI 渲染为 JPEG 资产（质量 85，控制体积）；返回 (path, name)。"""
    try:
        from PIL import Image
        pix = page.get_pixmap(dpi=_ASSET_DPI, alpha=False)
        img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=_ASSET_JPEG_QUALITY, optimize=True)
        data = buf.getvalue()
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(f"生成第 {page_no} 页图片资产失败：{_short(exc, 200)}")
    return _write_asset(ctx, data, "ai_page", page_no, ".jpg")


def _with_source_image(md_text: str, asset_name: str) -> str:
    """图片源：在 AI 整理后的 Markdown 末尾追加系统附加的原图（真实相对链接）。"""
    body = str(md_text or "").rstrip()
    return f"{body}\n\n## 原图\n\n![原图]({asset_name})\n"


def _ocr_reference(rapid_engine, ctx, image: Path, label: str, started: float, state: dict):
    """跑 RapidOCR 得到参考文本；非取消的失败返回空串并写 WARN（仍让 VLM 看图整理）。"""
    python = rapid_engine._ocr_python()
    worker = _ocr._worker_script()
    if not python or not Path(python).is_file():
        _warn(ctx, f"本地 OCR 环境不可用，{label} 的 AI 核验将没有参考文本：{_ocr._missing_env_message()}")
        state["ocr_failed"] = True
        return ""
    if not worker.is_file():
        _warn(ctx, f"本地 OCR 辅助脚本缺失（{worker}），{label} 的 AI 核验将没有参考文本")
        state["ocr_failed"] = True
        return ""
    try:
        text = rapid_engine._run_worker(
            ctx, python, str(worker), Path(image), label, _ocr._subprocess_env(), started, 120.0
        )
        state["ocr_called"] = True
        return str(text or "").strip()
    except CancelledError:
        raise
    except Exception as exc:  # noqa: BLE001
        _warn(ctx, f"RapidOCR 识别失败（{label}），AI 核验将没有参考文本：{_short(exc, 200)}")
        state["ocr_failed"] = True
        return ""


def _fallback_md(base_text: str, engine_name: str, reason: str) -> str:
    body = str(base_text or "").strip() or "（引擎未识别到文字）"
    return (
        f"> ⚠ 本地 AI 核验失败（{_short(reason, 200)}），以下为{engine_name}基础文本（未经 AI 整理）：\n\n"
        f"{body}"
    )


def _int_cfg(ctx, key: str, default: int, lo: int, hi: int) -> int:
    try:
        val = int(ctx.config.get(key, default))
    except (TypeError, ValueError):
        val = default
    return max(lo, min(hi, val))


@register
class AIMarkdownEngine(EngineAdapter):
    id = "ai_md"
    name = "本地 AI 整理（Qwen3-VL 4B）"
    priority = 25
    capabilities = {ext: {"ai_md"} for ext in (*IMAGE_EXTS, "pdf")}

    # ---------- 可用性 ----------
    def available(self):
        ok, reason, tags = _ensure_ollama(autostart=True, poll_total=6.0)
        if not ok:
            return False, reason, ""
        version = ""
        try:
            _st, ver = _http_json(_base_url() + "/api/version", timeout=1.5)
            v = str((ver or {}).get("version") or "").strip()
            if v:
                version = f"Ollama {v}"
        except Exception:  # noqa: BLE001
            version = ""
        text = f"{version} · {_model()}" if version else f"本地 · {_model()}"
        return True, "", text

    # ---------- 入口 ----------
    def convert(self, job, ctx):
        ctx.check_cancel()
        src = Path(job.src)
        target = (job.target or "").strip().lower().lstrip(".")
        ext = src.suffix.lower().lstrip(".")
        if target != "ai_md":
            raise ConversionError(f"AI 整理只支持输出 ai_md：{target or '(未指定)'}")
        if ext not in self.capabilities:
            raise ConversionError(
                f"AI 整理不支持该源格式：{ext or '(无扩展名)'}"
                "（支持 png/jpg/jpeg/bmp/tif/tiff/webp 与 pdf）"
            )
        if not src.exists() or not src.is_file():
            raise ConversionError(f"输入文件不存在：{src}")

        ctx.progress(0.01)
        ok, reason, _tags = _ensure_ollama(autostart=True, poll_total=8.0)
        if not ok:
            raise ConversionError(reason)

        started = time.monotonic()
        rapid = _ocr.RapidOCREngine()
        if ext == "pdf":
            content, assets = self._convert_pdf(ctx, src, rapid, started)
        else:
            content, assets = self._convert_image(ctx, src, rapid, started)
        ctx.check_cancel()
        out = ctx.temp_out("md")
        _ocr._write_text_atomic(ctx, out, "md", content)
        ctx.progress(0.99)
        # md 必须排第一（UI 双击/打开输出文件夹/历史摘要用 job.outputs[0]）；其后为图片资产
        return [out] + [Path(p) for p in assets]

    # ---------- 单张图片 ----------
    def _convert_image(self, ctx, src: Path, rapid, started: float):
        state = {"ocr_called": False, "ocr_failed": False}
        ctx.log(f"AI 整理：先用 RapidOCR 识别图片 {src.name}")
        ctx.progress(0.05)
        base = _ocr_reference(rapid, ctx, src, src.name, started, state)
        ctx.check_cancel()
        image_bytes, tmp = _prepare_image_for_ai(ctx, src, "src")
        try:
            ctx.log(f"AI 整理：原图 + RapidOCR 参考（{len(base)} 字）→ 本地模型 {_model()} 核验整理")
            ctx.progress(0.15)
            try:
                content = _call_ollama(
                    image_bytes, base, "RapidOCR", 3500,
                    kind="屏幕截图/图片",
                )
                ctx.check_cancel()
            except CancelledError:
                raise
            except Exception as exc:  # noqa: BLE001
                reason = _short(exc, 200)
                _warn(ctx, f"图片 {src.name} 的本地 AI 核验失败，已回退 RapidOCR 基础文本：{reason}")
                content = f"# {src.stem}\n\n{_fallback_md(base, 'RapidOCR', reason)}"
            ctx.progress(0.90)
        finally:
            _unlink(tmp)
        # 图片真正进 Markdown：先另存原图资产，再追加 ## 原图 + 相对链接（链接名 = 输出文件名）
        asset_path, asset_name = _make_image_asset(ctx, src)
        ctx.log(f"AI 整理：已附加原图资产 {asset_name}（{asset_path.stat().st_size} B）")
        content = _with_source_image(content.strip(), asset_name)
        ctx.check_cancel()
        ctx.progress(0.97)
        return content, [asset_path]

    # ---------- PDF 逐页 ----------
    def _convert_pdf(self, ctx, src: Path, rapid, started: float):
        try:
            fitz = _ocr._load_fitz()
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                "AI 整理处理 PDF 需要 PyMuPDF（pymupdf / fitz），但无法导入：" + _short(exc, 160)
            )
        try:
            doc = fitz.open(str(src))
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                f"无法打开 PDF {src.name}：文件可能已损坏或不是有效的 PDF（{_short(exc, 160)}）"
            )
        page_blocks = []
        assets = []
        try:
            if getattr(doc, "needs_pass", False):
                raise ConversionError(f"PDF 已加密（需要密码），无法处理：{src.name}")
            pages = int(getattr(doc, "page_count", 0) or 0)
            if pages <= 0:
                raise ConversionError(f"PDF 没有任何页面，无法处理：{src.name}")
            dpi = _int_cfg(ctx, "ai_pdf_dpi", DEFAULT_DPI, 120, 300)
            for i in range(pages):
                ctx.check_cancel()
                ctx.progress(0.02 + 0.94 * i / pages)
                png = ctx.unique_temp("png", f"_ai_p{i + 1}")
                extra = None
                try:
                    try:
                        page = doc.load_page(i)
                        pix = page.get_pixmap(dpi=dpi, alpha=False)
                        pix.save(str(png), output="png")
                        text_layer = page.get_text("text") or ""
                    except Exception as exc:  # noqa: BLE001
                        raise ConversionError(
                            f"渲染/读取 PDF 第 {i + 1} 页失败（{src.name}，共 {pages} 页）：{_short(exc, 160)}"
                        )
                    if not png.exists() or png.stat().st_size == 0:
                        raise ConversionError(f"渲染 PDF 第 {i + 1} 页失败：未生成图片（{src.name}）")
                    nonblank = len("".join(text_layer.split()))
                    label = f"{src.name} 第 {i + 1}/{pages} 页"
                    if nonblank >= _TEXT_MIN_CHARS:
                        engine_name = "PyMuPDF 文本层"
                        base = text_layer.strip()
                    else:
                        state = {"ocr_called": False, "ocr_failed": False}
                        ctx.log(
                            f"AI 整理：{label} 文本层过少（{nonblank} 字），按扫描页处理——先 RapidOCR"
                        )
                        base = _ocr_reference(rapid, ctx, png, label, started, state)
                        engine_name = "RapidOCR"
                    ctx.check_cancel()
                    image_bytes, extra = _prepare_image_for_ai(ctx, png, f"p{i + 1}")
                    ctx.log(
                        f"AI 整理：{label} 原图 + {engine_name} 参考（{len(base)} 字）"
                        f" → 本地模型 {_model()} 核验整理"
                    )
                    try:
                        page_md = _call_ollama(
                            image_bytes, base, engine_name, 1200,
                            kind="文档页/扫描页", page_note=f"\n（这是 PDF 第 {i + 1}/{pages} 页）",
                        )
                        ctx.check_cancel()
                    except CancelledError:
                        raise
                    except Exception as exc:  # noqa: BLE001
                        reason = _short(exc, 200)
                        _warn(ctx, f"{label} 的本地 AI 核验失败，已回退 {engine_name} 基础文本：{reason}")
                        page_md = _fallback_md(base, engine_name, reason)
                    # 每页都输出页面图资产（~140 DPI JPEG，文本页也输出）并在该页 Markdown 引用
                    asset_path, asset_name = _make_page_asset(ctx, page, i + 1)
                    assets.append(asset_path)
                    ctx.log(f"AI 整理：{label} 已附页面图资产 {asset_name}（{asset_path.stat().st_size} B）")
                    page_blocks.append(f"{page_md.strip()}\n\n![第 {i + 1} 页]({asset_name})")
                    ctx.progress(0.02 + 0.94 * (i + 1) / pages)
                finally:
                    _unlink(png)
                    _unlink(extra)
            blocks = [f"# {src.stem}"]
            for idx, text in enumerate(page_blocks, 1):
                blocks.append(f"## 第 {idx} 页\n\n{text}")
            return "\n\n".join(blocks) + "\n", assets
        finally:
            try:
                doc.close()
            except Exception:  # noqa: BLE001
                pass
