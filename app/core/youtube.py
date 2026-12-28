"""YouTube → Markdown（v1.1，纯逻辑、无 Tk）。

边界（交接 01 §3.3 / 02 §4.9 / 05 §6）：
- 只有 ``network_allowed is True`` 才允许联网；否则在启动任何子进程 / 任何网络动作前抛中文异常；
- 只调用 yt-dlp（元数据 → 字幕 → 无可用字幕时下载音频），转写只调用工作区本机 ASR 工具
  （``--engine auto``：SenseVoice 首选、faster-whisper 纯 CPU 兜底），**绝不调用任何云端转写**；
- 字幕优先：人工字幕 > 自动字幕 > 语言偏好；字幕文本为空当作无字幕；
- ``exit 0`` 不算成功：字幕 / 转写文本必须非空，Markdown 写盘后回读校验；
- 失败抛中文异常（含 stderr 摘要 ≤500 字）；子进程用参数列表、不弹黑窗、支持取消与超时。

返回 dict：{'path','title','method'('字幕'/'本地 ASR'),'engine','transcript_chars','video_id','url'}
其中字幕路径的 ``engine`` 为空字符串（未使用 ASR）。
"""
from __future__ import annotations

import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path
from typing import Callable, Optional
from urllib.parse import parse_qs, urlsplit

from engines.base import CancelledError, ConversionError, resolve_exe
from core import config as config_mod

# ---------------------------------------------------------------------------
# 常量 / 默认工具位置（测试可 monkeypatch 模块属性）
# ---------------------------------------------------------------------------
YT_DLP_DEFAULT = ""  # 在 设置 → 引擎路径（config.json engine_paths.yt_dlp）或 PATH 中配置
ASR_PYTHON = ""  # 本机 ASR 解释器：设置 → 引擎路径（engine_paths.asr_python）
ASR_SCRIPT = ""  # 本机 ASR 脚本（asr.py）：设置 → 引擎路径（engine_paths.asr_script）


def _asr_paths() -> tuple[str, str]:
    """ASR 解释器与脚本路径：优先 config.json → engine_paths.asr_python / asr_script。"""
    try:
        ep = (config_mod.load().get("engine_paths") or {})
    except Exception:
        ep = {}
    py = str(ep.get("asr_python") or ASR_PYTHON or "")
    script = str(ep.get("asr_script") or ASR_SCRIPT or "")
    return py, script

# 网络子进程（元数据 / 字幕 / 音频）每一步各自最多等 timeout 秒；
# ASR 是长任务，单独给 max(下限, timeout * 倍数)：默认 600s → 3 小时。
ASR_TIMEOUT_FACTOR = 18.0
ASR_TIMEOUT_MIN = 600.0

SUB_LANGS = "zh-Hans,zh-CN,zh,zh-Hant,en"
_SUB_LANG_PREF = ["zh-hans", "zh-cn", "zh", "zh-hant", "zh-tw", "en"]
_AUDIO_EXTS = {
    ".webm", ".m4a", ".mp3", ".opus", ".ogg", ".oga", ".wav", ".flac", ".aac",
    ".mp4", ".mkv", ".mov", ".avi", ".ts", ".m4v", ".weba", ".3gp", ".m4b",
}
CREATE_NO_WINDOW = 0x08000000 if sys.platform == "win32" else 0

_LOGIN_HINTS = (
    "sign in to confirm", "not a bot", "not a robot", "confirm you’re not a bot",
    "confirm you're not a bot", "cookies", "login required", "http error 403",
    "http error 429", "too many requests",
)
_NETWORK_HINTS = (
    "network is unreachable", "getaddrinfo", "name or service not known",
    "temporary failure in name resolution", "connection", "timed out", "timeout",
    "proxy", "ssl", "certificate", "unable to download webpage", "failed to resolve",
    "http error 5", "remote end closed", "unexpected_eof", "eof occurred",
    "failed to establish a new connection", "no route to host",
)
_VIDEO_HINTS = (
    "video unavailable", "this video is unavailable", "private video",
    "not available", "removed", "age-restricted", "members-only", "copyright",
    "requested format is not available",
)


class YouTubeError(ConversionError):
    """YouTube 转换失败（消息为中文、可操作）。"""


# ---------------------------------------------------------------------------
# 链接解析
# ---------------------------------------------------------------------------
_VIDEO_ID_RE = re.compile(r"^[A-Za-z0-9_-]{11}$")
_YOUTUBE_HOSTS = {
    "youtube.com", "www.youtube.com", "m.youtube.com", "music.youtube.com",
    "youtube-nocookie.com", "www.youtube-nocookie.com", "youtu.be", "www.youtu.be",
}
_BARE_HOST_RE = re.compile(r"^(?:www\.|m\.|music\.)?(?:youtube(?:-nocookie)?\.com|youtu\.be)/", re.I)


def parse_video_id(url_or_id: str) -> str:
    """从 YouTube 链接或纯 11 位 ID 中取视频 ID；不合法抛中文 ValueError。

    支持：watch?v=ID、youtu.be/ID、/shorts/ID、/live/ID、m.youtube.com/watch?v=ID
    （均可带 &t= 等参数），以及纯 11 位 ID；额外兼容 /embed/ID、/v/ID、无协议域名开头写法。
    """
    if not isinstance(url_or_id, str):
        raise ValueError("不是有效的 YouTube 链接：链接必须是文本")
    raw = url_or_id.strip()
    if not raw:
        raise ValueError("YouTube 链接为空：请粘贴视频链接或 11 位视频 ID")
    if _VIDEO_ID_RE.match(raw):
        return raw

    candidate = raw
    if "://" not in candidate:
        if _BARE_HOST_RE.match(candidate):
            candidate = "https://" + candidate
        else:
            raise ValueError(
                f"不是有效的 YouTube 链接：{raw[:120]}（仅支持 youtube.com / youtu.be 链接或 11 位视频 ID）"
            )
    try:
        parsed = urlsplit(candidate)
    except ValueError as exc:
        raise ValueError(f"不是有效的 YouTube 链接：{raw[:120]}") from exc
    scheme = (parsed.scheme or "").lower()
    if scheme not in ("http", "https"):
        raise ValueError(f"不是有效的 YouTube 链接：不支持协议 {scheme or '（空）'}")
    host = (parsed.hostname or "").lower().rstrip(".")
    if host not in _YOUTUBE_HOSTS:
        raise ValueError(
            f"不是有效的 YouTube 链接：域名 {host or '（空）'} 不是 YouTube"
        )

    path = parsed.path or ""
    segments = [s for s in path.split("/") if s]
    video_id = ""

    if host in ("youtu.be", "www.youtu.be"):
        if len(segments) == 1:
            video_id = segments[0]
    else:
        if segments:
            head = segments[0].lower()
            if head == "watch":
                video_id = (parse_qs(parsed.query).get("v") or [""])[0]
            elif head in ("shorts", "live", "embed", "v"):
                if len(segments) >= 2:
                    video_id = segments[1]

    if not video_id:
        raise ValueError("不是有效的 YouTube 链接：缺少 11 位视频 ID")
    if not _VIDEO_ID_RE.match(video_id):
        raise ValueError(
            "不是有效的 YouTube 链接：视频 ID 不合法（应为 11 位字母、数字、- 或 _）"
        )
    return video_id


# ---------------------------------------------------------------------------
# 子进程（参数列表 / 无黑窗 / 取消 / 超时）
# ---------------------------------------------------------------------------
def _decode(data) -> str:
    if data is None:
        return ""
    if isinstance(data, bytes):
        return data.decode("utf-8", errors="replace")
    return str(data)


def _terminate(proc) -> None:
    try:
        proc.terminate()
        try:
            proc.wait(timeout=3)
        except Exception:
            proc.kill()
            proc.wait(timeout=3)
    except Exception:
        pass


def _run(cmd, timeout=None, cancel_event=None, cwd=None, env=None) -> tuple[int, str, str]:
    """运行子进程并返回 (returncode, stdout, stderr)。

    - 只用参数列表（绝不 shell=True）；Windows 下隐藏控制台窗口；
    - 每 0.2s 轮询 cancel_event，命中则终止子进程并抛 ``CancelledError``；
    - 超时则终止子进程并抛内置 ``TimeoutError``；非 0 退出码由调用方处理。
    """
    args = [str(a) for a in cmd]
    kwargs: dict = {}
    if sys.platform == "win32":
        kwargs["creationflags"] = CREATE_NO_WINDOW
    try:
        proc = subprocess.Popen(
            args,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            cwd=str(cwd) if cwd is not None else None,
            env=env,
            shell=False,
            **kwargs,
        )
    except FileNotFoundError as exc:
        raise YouTubeError(
            f"未找到程序：{args[0]}。请确认已安装，或在 设置 → 引擎路径 中指定对应路径后重试。"
        ) from exc
    except OSError as exc:
        raise YouTubeError(f"无法启动程序 {args[0]}：{exc}") from exc

    start = time.monotonic()
    out = err = b""
    try:
        while True:
            if cancel_event is not None and cancel_event.is_set():
                _terminate(proc)
                raise CancelledError("用户已取消")
            wait = 0.2
            if timeout is not None:
                remaining = float(timeout) - (time.monotonic() - start)
                if remaining <= 0:
                    _terminate(proc)
                    raise TimeoutError(
                        f"子进程执行超时（超过 {int(float(timeout))} 秒），已终止：{Path(args[0]).name}"
                    )
                wait = min(wait, remaining)
            try:
                out, err = proc.communicate(timeout=wait)
                break
            except subprocess.TimeoutExpired:
                continue
    finally:
        if proc.poll() is None:
            _terminate(proc)
    rc = proc.returncode if proc.returncode is not None else -1
    return rc, _decode(out), _decode(err)


def _check_cancel(cancel_event) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise CancelledError("用户已取消")


def _child_env() -> dict:
    env = os.environ.copy()
    # 让 yt-dlp / ASR 的管道输出稳定为 UTF-8，避免 Windows 代码页乱码
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    return env


def _emit(log: Optional[Callable[[str], None]], message: str) -> None:
    if log is None:
        return
    try:
        log(str(message))
    except Exception:
        # 日志回调失败不应中断转换
        pass


# ---------------------------------------------------------------------------
# 文本 / 错误摘要
# ---------------------------------------------------------------------------
def _summary(text: str, limit: int = 500) -> str:
    """stderr/stdout 摘要：压缩空行，最多 limit 字（保留末尾，错误通常在最后）。"""
    t = (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not t:
        return ""
    lines = [ln.rstrip() for ln in t.split("\n")]
    out: list[str] = []
    blank = False
    for ln in lines:
        if not ln.strip():
            if not blank:
                out.append("")
            blank = True
        else:
            out.append(ln)
            blank = False
    t = "\n".join(out).strip()
    if len(t) > limit:
        t = "…" + t[-(limit - 1):]
    return t


def _ytdlp_error(stage: str, rc: int, stderr: str, stdout: str = "") -> str:
    raw = (stderr or "").strip() or (stdout or "").strip()
    low = raw.lower()
    if any(k in low for k in _LOGIN_HINTS):
        hint = "YouTube 拒绝了访问（可能需要登录或人机校验，当前环境无法完成）"
    elif any(k in low for k in _NETWORK_HINTS):
        hint = "网络不可用或无法访问 YouTube（请检查网络连接、代理设置，或稍后重试）"
    elif any(k in low for k in _VIDEO_HINTS):
        hint = "视频不可用（可能已删除、私有、受限、地区屏蔽，或没有可下载的音频流）"
    else:
        hint = "yt-dlp 执行失败"
    return (
        f"{stage}失败（退出码 {rc}）：{hint}。"
        f"stderr 摘要：{_summary(raw) or '无错误输出'}"
    )


# ---------------------------------------------------------------------------
# 字幕解析
# ---------------------------------------------------------------------------
_TS_LINE_RE = re.compile(r"^\s*\d{1,4}:\d{1,2}(?::\d{1,2})?[.,]\d{1,3}\s*-->\s*")
_TAG_RE = re.compile(r"<[^>]*>")
_ASS_TAG_RE = re.compile(r"\{\\[^}]*\}")
_WS_RE = re.compile(r"\s+")


def _clean_caption_line(line: str) -> str:
    s = _TAG_RE.sub("", line)          # <00:00:00.560>、</c>、<c.color>、<i>、<font ...>
    s = _ASS_TAG_RE.sub("", s)         # {\an8} 等 ASS 样式标签
    s = html.unescape(s)               # &amp; &nbsp; &#39; ...
    s = s.replace("\u200b", "").replace("\xa0", " ")
    s = _WS_RE.sub(" ", s).strip()
    return s


def _parse_cues(text: str) -> list[list[str]]:
    """按空行切块，每块取时间轴行之后的文本行；没有时间轴行的块（WEBVTT / NOTE / STYLE）丢弃。"""
    blocks = re.split(r"\n{2,}", text)
    cues: list[list[str]] = []
    for block in blocks:
        lines = block.split("\n")
        ts_index = None
        for i, line in enumerate(lines):
            if _TS_LINE_RE.match(line):
                ts_index = i
                break
        if ts_index is None:
            continue
        cues.append(lines[ts_index + 1:])
    return cues


def parse_subtitle_text(raw) -> str:
    """把 SRT/VTT 字幕解析成纯文本（每行一段，段间空行）。空/无内容返回 ""。

    - 去序号 / 时间轴 / 内联时间戳 / HTML 与样式标签，HTML 实体反转义；
    - 兼容 CRLF、BOM、中文；
    - 自动字幕滚动重复：若当前 cue 行以「上一条 cue 的全部行」开头，只保留新增行；
      相邻重复行也会被合并（不重复输出）。
    """
    if raw is None:
        return ""
    if isinstance(raw, (bytes, bytearray)):
        raw = raw.decode("utf-8-sig", errors="replace")
    text = str(raw).replace("\ufeff", "").replace("\r\n", "\n").replace("\r", "\n")
    paragraphs: list[str] = []
    prev_all: list[str] = []

    for cue_lines in _parse_cues(text):
        cleaned: list[str] = []
        for line in cue_lines:
            s = _clean_caption_line(line)
            if not s:
                continue
            if cleaned and s == cleaned[-1]:
                continue  # 同一 cue 内相邻重复
            cleaned.append(s)
        if not cleaned:
            continue

        if prev_all and cleaned[: len(prev_all)] == prev_all:
            remaining = cleaned[len(prev_all):]
        else:
            remaining = cleaned

        for line in remaining:
            if paragraphs and line == paragraphs[-1]:
                continue
            paragraphs.append(line)
        prev_all = cleaned

    return "\n\n".join(paragraphs)


def _normalize_transcript(text: str) -> str:
    """ASR 纯文本归一：逐行去空白、去空行，每行成段，段间空行。"""
    if not text:
        return ""
    t = str(text).replace("\ufeff", "").replace("\r\n", "\n").replace("\r", "\n")
    paragraphs: list[str] = []
    for line in t.split("\n"):
        s = _WS_RE.sub(" ", line).strip()
        if not s:
            continue
        if paragraphs and s == paragraphs[-1]:
            continue
        paragraphs.append(s)
    return "\n\n".join(paragraphs)


# ---------------------------------------------------------------------------
# 字幕文件挑选
# ---------------------------------------------------------------------------
def _extract_lang(path: Path, video_id: str) -> str:
    stem = path.stem
    prefix = video_id + "."
    if stem.startswith(prefix):
        return stem[len(prefix):]
    if "." in stem:
        return stem.rsplit(".", 1)[-1]
    return stem


def _lang_priority(lang: str) -> int:
    low = (lang or "").lower()
    base = low[:-5] if low.endswith("-orig") else low
    for i, pref in enumerate(_SUB_LANG_PREF):
        if base == pref:
            return i * 2
    for i, pref in enumerate(_SUB_LANG_PREF):
        if base.startswith(pref + "-") or (pref == "zh" and base.startswith("zh")):
            return i * 2 + 1
    return 50


def _subtitle_candidates(sub_dir: Path, video_id: str, info: dict):
    """返回按 (人工字幕 > 自动字幕, 语言偏好, 文件名) 排序的 (path, lang, is_manual) 列表。"""
    if not sub_dir.is_dir():
        return []
    subs = info.get("subtitles") if isinstance(info.get("subtitles"), dict) else {}
    autos = info.get("automatic_captions") if isinstance(info.get("automatic_captions"), dict) else {}
    manual_keys = {str(k).lower() for k in subs.keys() if str(k).lower() != "live_chat"}
    auto_keys = {str(k).lower() for k in autos.keys()}

    files = []
    for p in sub_dir.rglob("*"):
        try:
            if p.is_file() and p.suffix.lower() in (".srt", ".vtt") and p.stat().st_size > 0:
                files.append(p)
        except OSError:
            continue

    ranked = []
    for p in files:
        lang = _extract_lang(p, video_id)
        low = lang.lower()
        base = low[:-5] if low.endswith("-orig") else low
        is_manual = low in manual_keys or base in manual_keys
        if not is_manual and not (low in auto_keys or base in auto_keys):
            # 元数据没列出该语种：无法确认人工来源，按自动字幕排（保守）
            is_manual = False
        ranked.append(((0 if is_manual else 1, _lang_priority(lang), p.name.lower()), p, lang, is_manual))
    ranked.sort(key=lambda item: item[0])
    return [(p, lang, is_manual) for _, p, lang, is_manual in ranked]


# ---------------------------------------------------------------------------
# 元数据 / 文件名 / 写盘
# ---------------------------------------------------------------------------
def _parse_info_json(stdout: str) -> Optional[dict]:
    text = (stdout or "").strip()
    if not text:
        return None
    try:
        data = json.loads(text)
    except ValueError:
        start = text.find("{")
        end = text.rfind("}")
        if start < 0 or end <= start:
            return None
        try:
            data = json.loads(text[start:end + 1])
        except ValueError:
            return None
    if isinstance(data, dict) and data.get("_type") == "playlist" and data.get("entries"):
        entries = [e for e in data.get("entries") or [] if isinstance(e, dict)]
        if entries:
            data = entries[0]
    return data if isinstance(data, dict) else None


def _format_date(value) -> str:
    s = str(value or "").strip()
    if not s:
        return "未知"
    if re.fullmatch(r"\d{8}", s):
        return f"{s[0:4]}-{s[4:6]}-{s[6:8]}"
    return s


def _format_duration(value) -> str:
    try:
        sec = int(round(float(value)))
    except (TypeError, ValueError):
        return "未知"
    if sec < 0:
        return "未知"
    h, rem = divmod(sec, 3600)
    m, s = divmod(rem, 60)
    if h:
        return f"{h}:{m:02d}:{s:02d}"
    return f"{m}:{s:02d}"


def _clean_title(value) -> str:
    s = _WS_RE.sub(" ", str(value or "")).strip()
    return s


_INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f\x7f]')
_WINDOWS_RESERVED = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def sanitize_filename(title: str, max_len: int = 80) -> str:
    """清洗标题为 Windows 安全文件名：非法字符与控制字符→_，去首尾空格和点，最长 max_len。"""
    s = str(title or "")
    s = _INVALID_FILENAME_RE.sub("_", s)
    s = _WS_RE.sub(" ", s).strip(" .")
    if len(s) > max_len:
        s = s[:max_len].rstrip(" .")
    if not s:
        s = "YouTube 视频"
    # Windows 保留设备名（含带扩展名的形式）加前缀规避
    if s.upper() in _WINDOWS_RESERVED or s.split(".")[0].strip().upper() in _WINDOWS_RESERVED:
        s = ("_" + s)[:max_len].rstrip(" .") or "_"
    return s


def _reserve_unique_path(out_dir: Path, stem: str, ext: str = ".md") -> Path:
    """独占创建候选文件占位，保证绝不覆盖已有文件；重名加 ' (1)'、' (2)' …"""
    n = 0
    while True:
        name = f"{stem}{ext}" if n == 0 else f"{stem} ({n}){ext}"
        candidate = out_dir / name
        try:
            fd = os.open(str(candidate), os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o666)
        except FileExistsError:
            n += 1
            continue
        except OSError as exc:
            raise YouTubeError(f"无法在输出目录创建文件（{candidate}）：{exc}") from exc
        try:
            os.close(fd)
        except OSError:
            pass
        return candidate


def _write_markdown_atomic(out_dir: Path, stem: str, content: str) -> Path:
    """原子写：先写同目录临时文件并 fsync，os.replace 到独占占位的最终名，最后回读校验。"""
    tmp = out_dir / f".youtube_{uuid.uuid4().hex}.part"
    final: Optional[Path] = None
    success = False
    try:
        with open(tmp, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(content)
            fh.flush()
            try:
                os.fsync(fh.fileno())
            except OSError:
                pass
        final = _reserve_unique_path(out_dir, stem, ".md")
        os.replace(tmp, final)
        written = final.read_text(encoding="utf-8")
        if not written.strip() or "## 正文" not in written or content.strip() not in written:
            raise YouTubeError("写入校验失败：Markdown 产物为空或不完整。")
        success = True
        return final
    except YouTubeError:
        raise
    except OSError as exc:
        raise YouTubeError(f"写入 Markdown 失败：{exc}") from exc
    finally:
        try:
            if tmp.exists():
                tmp.unlink()
        except OSError:
            pass
        if not success and final is not None:
            try:
                final.unlink(missing_ok=True)
            except OSError:
                pass


# ---------------------------------------------------------------------------
# ASR 引擎识别
# ---------------------------------------------------------------------------
def _detect_asr_engine(text: str) -> tuple[str, str]:
    """从 asr.py 的 stderr 日志判断实际引擎；返回 (engine_label, downgrade_line)。"""
    t = text or ""
    downgrade = ""
    for line in t.splitlines():
        s = line.strip()
        if not s:
            continue
        if "自动降级到 faster-whisper" in s:
            downgrade = s
            break
        if "SenseVoice 失败" in s and "faster-whisper" in s:
            downgrade = s
            break
    if downgrade:
        return "faster-whisper", downgrade
    if "引擎：sensevoice" in t or "sensevoice 初始化完成" in t:
        return "SenseVoice", ""
    if re.search(r"模型：.+（(?:int8|float32)", t) or "加载 faster-whisper" in t or "WhisperModel" in t:
        return "faster-whisper", ""
    return "未知", ""


# ---------------------------------------------------------------------------
# Markdown
# ---------------------------------------------------------------------------
def _build_markdown(title: str, url: str, uploader: str, date: str, duration: str,
                    method: str, engine: str, body: str) -> str:
    if method == "字幕":
        how = "字幕"
    else:
        how = f"本地 ASR（{engine or '未知'}）"
    meta = [
        f"- 来源 URL：{url}",
        f"- 频道/上传者：{uploader or '未知'}",
        f"- 发布日期：{date or '未知'}",
        f"- 时长：{duration or '未知'}",
        f"- 获取方式：{how}",
    ]
    return f"# {title}\n\n" + "\n".join(meta) + "\n\n## 正文\n\n" + body.strip() + "\n"


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def youtube_to_markdown(
    url,
    out_dir,
    *,
    log=None,
    cancel_event=None,
    network_allowed=False,
    timeout=600,
) -> dict:
    """YouTube 视频 → Markdown（字幕优先；无字幕下载音频并用本机离线 ASR）。

    参数：
      url              YouTube 链接（watch / youtu.be / shorts / live …）或 11 位 ID
      out_dir          输出目录（不存在则创建）
      log              可选回调 log(str)
      cancel_event     可选 threading.Event；置位后终止当前子进程并抛 CancelledError
      network_allowed  必须 **显式** 为 True（调用方从 config.load()['network_allowed'] 取值传入）
      timeout          元数据 / 字幕 / 音频每个网络步骤的超时秒数（默认 600）；
                       ASR 另给 max(ASR_TIMEOUT_MIN, timeout * ASR_TIMEOUT_FACTOR)
    返回 dict：{'path','title','method','engine','transcript_chars','video_id','url'}
    """
    emit = lambda msg: _emit(log, msg)  # noqa: E731

    # ---- 联网闸门：必须在任何子进程 / 网络动作之前 ----
    if network_allowed is not True:
        raise YouTubeError(
            "联网功能已关闭：请到 设置 → 隐私 勾选『允许联网（仅 YouTube 下载字幕/音频）』后再使用"
        )
    video_id = parse_video_id(url)
    try:
        timeout_f = float(timeout)
    except (TypeError, ValueError):
        timeout_f = 600.0
    if timeout_f <= 0:
        timeout_f = 600.0

    if out_dir is None or not str(out_dir).strip():
        raise YouTubeError("未指定输出目录：请先选择 Markdown 的保存位置。")
    out_path = Path(os.path.expandvars(str(out_dir).strip())).expanduser()

    emit("[联网] 用户已显式开启联网（network_allowed=True）；本次只访问 YouTube 获取该视频的元数据/字幕/音频")
    emit("[联网] 正在访问 YouTube…（yt-dlp 获取视频信息）")
    _check_cancel(cancel_event)

    yt_dlp = resolve_exe("yt_dlp", ["yt-dlp", "yt-dlp.exe"], [YT_DLP_DEFAULT])
    if not yt_dlp:
        raise YouTubeError(
            "未找到 yt-dlp：请确认已安装 yt-dlp，或在 设置 → 引擎路径 中指定 yt_dlp 后重试。"
        )

    # 临时目录优先放在 <项目根>/tmp（与 runner.JobContext 的 scratch 约定一致）：
    # 子进程（yt-dlp / 本机 ASR 及其 ffmpeg）需要可写；系统 Temp 在受限环境里可能不可写。
    tmp_root: Optional[Path] = None
    try:
        tmp_root = Path(config_mod.ROOT) / "tmp"
        tmp_root.mkdir(parents=True, exist_ok=True)
        tmpdir = Path(tempfile.mkdtemp(prefix=f"youtube_{video_id}_", dir=str(tmp_root)))
    except OSError:
        tmp_root = None
        try:
            tmpdir = Path(tempfile.mkdtemp(prefix="fmtconv_youtube_"))
        except OSError as exc:
            raise YouTubeError(f"无法创建临时目录：{exc}") from exc
    env = _child_env()

    try:
        # ---- 1) 元数据 ----
        meta_cmd = [
            yt_dlp, "--dump-single-json", "--skip-download", "--no-warnings",
            "--no-playlist", url,
        ]
        try:
            rc, out, err = _run(meta_cmd, timeout=timeout_f, cancel_event=cancel_event, cwd=tmpdir, env=env)
        except TimeoutError as exc:
            raise YouTubeError(
                f"获取视频信息超时（超过 {int(timeout_f)} 秒）：网络慢或无法访问 YouTube。请检查网络/代理后重试。"
            ) from exc
        if rc != 0:
            raise YouTubeError(_ytdlp_error("获取视频信息", rc, err, out))
        info = _parse_info_json(out)
        if info is None:
            raise YouTubeError(
                "yt-dlp 返回的视频信息无法解析（不是有效 JSON）。stderr 摘要："
                + (_summary(err) or "无")
            )
        _check_cancel(cancel_event)

        title = _clean_title(info.get("title") or info.get("fulltitle") or f"YouTube {video_id}")
        if not title:
            title = f"YouTube {video_id}"
        uploader = _clean_title(info.get("channel") or info.get("uploader") or "")
        date = _format_date(info.get("upload_date"))
        duration = _format_duration(info.get("duration"))
        source_url = _clean_title(info.get("webpage_url") or "") or f"https://www.youtube.com/watch?v={video_id}"
        emit(f"[信息] 视频：{title}｜频道/上传者：{uploader or '未知'}｜时长：{duration}")

        # ---- 2) 字幕优先 ----
        sub_dir = tmpdir / "sub"
        sub_dir.mkdir(parents=True, exist_ok=True)
        sub_cmd = [
            yt_dlp, "--skip-download", "--write-subs", "--write-auto-subs",
            "--sub-langs", SUB_LANGS, "--sub-format", "vtt", "--convert-subs", "srt",
            "--no-warnings", "--no-playlist",
            "-o", str(sub_dir / "%(id)s.%(ext)s"), url,
        ]
        emit("[字幕] 正在尝试获取字幕（优先人工字幕，其次自动字幕；语种顺序 " + SUB_LANGS + "）…")
        sub_rc: Optional[int] = None
        sub_err = ""
        try:
            sub_rc, _sub_out, sub_err = _run(
                sub_cmd, timeout=timeout_f, cancel_event=cancel_event, cwd=tmpdir, env=env
            )
        except TimeoutError:
            emit(f"[字幕] 下载字幕超时（超过 {int(timeout_f)} 秒），继续尝试下载音频 + 本机离线 ASR")
        if sub_rc is not None and sub_rc != 0:
            emit(
                f"[字幕] 获取字幕失败（退出码 {sub_rc}），继续尝试音频 + 本机离线 ASR；"
                f"stderr 摘要：{_summary(sub_err) or '无错误输出'}"
            )
        _check_cancel(cancel_event)

        subtitle_text = ""
        subtitle_info = None
        for sub_path, sub_lang, is_manual in _subtitle_candidates(sub_dir, video_id, info):
            try:
                raw = sub_path.read_text(encoding="utf-8-sig", errors="replace")
            except OSError as exc:
                emit(f"[字幕] 读取字幕文件 {sub_path.name} 失败，跳过：{exc}")
                continue
            parsed = parse_subtitle_text(raw).strip()
            if parsed:
                subtitle_text = parsed
                subtitle_info = (sub_path, sub_lang, is_manual)
                break
            emit(f"[字幕] 字幕文件 {sub_path.name} 解析后为空，跳过")

        if subtitle_info is not None:
            sub_path, sub_lang, is_manual = subtitle_info
            kind = "人工" if is_manual else "自动"
            emit(
                f"[字幕] 使用{kind}字幕（语种 {sub_lang or '未知'}）：{sub_path.name}，"
                f"正文 {len(subtitle_text)} 字符"
            )
            method = "字幕"
            engine = ""
            body = subtitle_text
        else:
            emit("[字幕] 没有可用字幕（无字幕文件或字幕文本为空），改用音频下载 + 本机离线 ASR")

            # ---- 3) 下载音频（原样交给 ASR，不转码）----
            audio_dir = tmpdir / "audio"
            audio_dir.mkdir(parents=True, exist_ok=True)
            audio_cmd = [
                yt_dlp, "-f", "bestaudio/best", "--no-playlist", "--no-warnings",
                "-o", str(audio_dir / "%(id)s.%(ext)s"), url,
            ]
            emit("[音频] 正在下载音频（bestaudio/best，不转码）…")
            try:
                rc, out, err = _run(audio_cmd, timeout=timeout_f, cancel_event=cancel_event, cwd=tmpdir, env=env)
            except TimeoutError as exc:
                raise YouTubeError(
                    f"下载音频超时（超过 {int(timeout_f)} 秒），已终止：网络慢或无法访问 YouTube。"
                ) from exc
            if rc != 0:
                raise YouTubeError(_ytdlp_error("下载音频", rc, err, out))
            _check_cancel(cancel_event)

            audio_files = []
            for p in audio_dir.rglob("*"):
                try:
                    if (
                        p.is_file()
                        and p.suffix.lower() in _AUDIO_EXTS
                        and not p.name.startswith(".")
                        and p.stat().st_size > 0
                    ):
                        audio_files.append(p)
                except OSError:
                    continue
            if not audio_files:
                raise YouTubeError(
                    "音频下载结束但未找到有效音频文件（yt-dlp 未产出内容）。请检查网络后重试。"
                )
            audio_file = max(audio_files, key=lambda p: p.stat().st_size)
            size_mb = audio_file.stat().st_size / (1024 * 1024)
            emit(f"[音频] 已下载：{audio_file.name}（{size_mb:.2f} MB），交给本机离线 ASR（音频不出本机）")

            # ---- 4) 本机离线 ASR：SenseVoice 首选，faster-whisper 兜底；禁止云端 ----
            asr_python, asr_script = _asr_paths()
            if not Path(asr_python).is_file() or not Path(asr_script).is_file():
                raise YouTubeError(
                    "本机离线 ASR 工具不可用：未找到 "
                    f"{asr_python or '(未配置 ASR Python)'} 或 {asr_script or '(未配置 asr.py)'}。"
                    "已停止，不会改用任何云端转写；请在 设置 → 引擎路径 指定 ASR Python 与 ASR 脚本（或在 config.json 的 engine_paths 配置 asr_python / asr_script）后重试。"
                )
            asr_dir = tmpdir / "asr"
            asr_dir.mkdir(parents=True, exist_ok=True)
            asr_tmp = asr_dir / "tmp"
            asr_tmp.mkdir(parents=True, exist_ok=True)
            asr_out = asr_dir / "transcript.txt"
            asr_env = _child_env()
            asr_cmd = [
                asr_python, asr_script, str(audio_file),
                "--engine", "auto", "-f", "text", "-o", str(asr_out),
                "-l", "auto", "--tmp", str(asr_tmp),
            ]
            asr_timeout = max(ASR_TIMEOUT_MIN, timeout_f * ASR_TIMEOUT_FACTOR)
            emit(
                f"[ASR] 开始本机离线转写（SenseVoice 首选，faster-whisper 纯 CPU 兜底；"
                f"超时 {int(asr_timeout)} 秒；不使用云端）…"
            )
            try:
                rc, out, err = _run(asr_cmd, timeout=asr_timeout, cancel_event=cancel_event, cwd=asr_dir, env=asr_env)
            except TimeoutError as exc:
                raise YouTubeError(
                    f"本机离线 ASR 转写超时（超过 {int(asr_timeout)} 秒），已终止。未改用任何云端转写。"
                ) from exc

            asr_logs = (err or "") + "\n" + (out or "")
            engine, downgrade = _detect_asr_engine(asr_logs)
            if downgrade:
                emit(f"[降级] SenseVoice 未给出结果，由 faster-whisper 兜底（原因见下）：{_summary(downgrade, 300)}")
            if rc != 0:
                raise YouTubeError(
                    f"本机离线 ASR 转写失败（退出码 {rc}；引擎 {engine}）："
                    f"{_summary(err or out) or '无错误输出'}。未改用任何云端转写。"
                )
            if not asr_out.is_file():
                raise YouTubeError(
                    f"本机离线 ASR 进程已结束（退出码 {rc}）但未生成转写文件。未改用任何云端转写。"
                )
            try:
                asr_raw = asr_out.read_text(encoding="utf-8-sig", errors="replace")
            except OSError as exc:
                raise YouTubeError(f"读取本机 ASR 转写结果失败：{exc}") from exc
            body = _normalize_transcript(asr_raw)
            if not body.strip():
                raise YouTubeError(
                    f"本机离线 ASR 已结束（退出码 {rc}，引擎 {engine}）但转写文本为空"
                    "（可能音频中没有可识别语音或识别失败）。未改用任何云端转写。"
                )
            method = "本地 ASR"
            emit(
                f"[ASR] 本机离线转写完成：实际引擎 {engine}"
                + ("（由 faster-whisper 降级兜底）" if downgrade else "")
                + f"，正文 {len(body)} 字符；未使用任何云端转写"
            )

        # ---- 5) 生成 Markdown 并原子写盘（不覆盖同名文件）----
        markdown = _build_markdown(title, source_url, uploader, date, duration, method, engine, body)
        try:
            out_path.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise YouTubeError(f"无法创建输出目录 {out_path}：{exc}") from exc
        stem = sanitize_filename(title, 80)
        final_path = _write_markdown_atomic(out_path, stem, markdown)
        emit(f"[完成] 已生成 Markdown：{final_path}（{method}{('：' + engine) if engine else ''}，正文 {len(body)} 字符）")

        return {
            "path": str(final_path),
            "title": title,
            "method": method,
            "engine": engine,
            "transcript_chars": len(body),
            "video_id": video_id,
            "url": source_url,
        }
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
        if tmp_root is not None:
            try:
                if tmp_root.exists() and not any(tmp_root.iterdir()):
                    tmp_root.rmdir()
            except OSError:
                pass
