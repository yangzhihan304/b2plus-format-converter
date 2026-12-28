"""网页链接 / GitHub 仓库 → 结构化 Markdown（v1.2，纯逻辑、无 Tk）。

边界与安全约定：
- 只有 ``network_allowed is True`` 才允许发起任何网络动作；否则在 DNS / socket / 子进程之前
  立即抛中文 ``WebMDError``（消息以「联网功能已关闭…」开头）。
- 只支持 http/https；拒绝 localhost、回环、私网、链路本地、保留地址等（IP 字面量与域名解析
  结果都会检查）；重定向目标同样校验。``_allow_private_for_test`` 仅供本地测试临时置 True，
  生产代码不得设置。
- 请求使用标准库 urllib（GET，不执行脚本、不提交表单），单次 socket 超时 ≤30s，总时长受
  ``timeout`` 约束，响应体上限 ``MAX_BYTES``（默认 5 MB）。
- 普通网页：抓取 HTML → 写项目 ``tmp/`` 下临时 HTML 文件 → MarkItDown 的本地文件接口
  （``convert_local``，``enable_plugins=False``，不传 LLM、绝不把 URL 字符串交给 ``convert``）→
  空结果/失败时回退为去除 script/style 的简单 HTML 文本提取。导航/页脚等页面文字保留。
- GitHub 仓库：GitHub 官方 REST API（User-Agent + Accept: application/vnd.github+json；
  环境变量 ``GITHUB_TOKEN`` 存在时只发往 API，绝不写入日志/文件）→ 元数据表、README、
  文件树表格、最新 Release、贡献者数。API 限流（403/429）或不可用时回退到抓取 GitHub 网页
  HTML 再 HTML→Markdown：尽量从网页内嵌 JSON 补充「仓库信息」表（Stars/Forks/Watchers/许可证/
  默认分支/话题）与顶层文件列表，并优先只转 README 的 <article>；解析不到则退化为整页
  <main> 的可见文字。仓库不存在（404）给出中文错误。
- 输出文件名清洗（Windows 非法字符 → ``_``、≤80 字符、保留设备名规避），重名自动加
  `` (1)`` / `` (2)``，绝不覆盖；原子写（同目录 .tmp + os.replace）并回读校验，UTF-8。

对外接口：
- ``is_github_repo_url(url) -> (owner, repo, subpath) | None``
- ``fetch_url_to_markdown(url, out_dir, *, network_allowed=False, log=None, cancel_event=None, timeout=60)``
- ``github_repo_to_markdown(url, out_dir, *, network_allowed=False, log=None, cancel_event=None, timeout=60)``
- ``WebMDError``（中文消息）；取消时抛 ``engines.base.CancelledError``。

返回 dict：{'path','title','kind'('github_repo'|'web'),'url','chars','notes'}。
"""
from __future__ import annotations

import base64
import codecs
import html as html_lib
import http.client
import io
import ipaddress
import json
import os
import re
import socket
import time
import uuid
from dataclasses import dataclass
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Callable, Optional
from urllib.error import HTTPError, URLError
from urllib.parse import quote, unquote, urljoin, urlsplit, urlunsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener

try:  # 正常以 ``core.webmd`` 导入（app 目录在 sys.path 上）
    from engines.base import CancelledError, ConversionError
except Exception:  # pragma: no cover - 兼容 ``app.core.webmd`` 导入方式
    try:
        from app.engines.base import CancelledError, ConversionError
    except Exception:  # pragma: no cover - 极简兜底，保证模块可独立导入
        class ConversionError(Exception):
            """转换失败（消息应为中文、可操作）。"""

        class CancelledError(Exception):
            """用户取消。"""

# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------
NETWORK_DISABLED_MESSAGE = (
    "联网功能已关闭：请到 设置 → 隐私 勾选『允许联网（仅 YouTube→Markdown 与 "
    "网页/GitHub→Markdown 使用）』后再使用"
)

PROJECT_ROOT = Path(__file__).resolve().parents[2]
TMP_DIR = PROJECT_ROOT / "tmp"          # 临时 HTML 只写项目 tmp/，不写系统 temp
GITHUB_API_BASE = "https://api.github.com"
GITHUB_WEB_BASE = "https://github.com"
RAW_GITHUB_BASE = "https://raw.githubusercontent.com"

MAX_BYTES = 5 * 1024 * 1024            # 响应体上限 ~5 MB
SOCKET_TIMEOUT = 30.0                   # 单次 socket 读写超时
CHUNK_SIZE = 64 * 1024
MAX_TREE_ROWS = 300                     # 文件列表最多 300 行
MAX_TREE_DEPTH = 3                      # 文件列表最多递归 3 层
MAX_README_CHARS = 200_000
MAX_RELEASE_BODY_CHARS = 4_000
MAX_TITLE_CHARS = 200

# 仅供本地 HTTP 测试覆盖：默认 False（安全）。测试结束必须复位。
_allow_private_for_test = False

_USER_AGENT = "FormatConverter/1.2 (Windows; WebMD)"
_BROWSER_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36 FormatConverter/1.2"
)


class WebMDError(ConversionError):
    """网页 / GitHub → Markdown 失败（消息为中文、可操作）。"""


class _GitHubApiProblem(Exception):
    """GitHub API 非 200 响应（内部使用，由主流程翻译成回退或中文错误）。"""

    def __init__(self, message: str, *, status: Optional[int] = None,
                 rate_limited: bool = False, not_found: bool = False):
        super().__init__(message)
        self.message = message
        self.status = status
        self.rate_limited = rate_limited
        self.not_found = not_found


# ---------------------------------------------------------------------------
# 小工具
# ---------------------------------------------------------------------------
def _emit(log: Optional[Callable[[str], None]], message: str) -> None:
    if log is None:
        return
    try:
        log(str(message))
    except Exception:  # noqa: BLE001 - 日志回调失败不应中断转换
        pass


def _check_cancel(cancel_event) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise CancelledError("用户已取消")


def _require_network(network_allowed) -> None:
    """联网闸门：必须显式传入 True；任何网络动作之前调用。"""
    if network_allowed is not True:
        raise WebMDError(NETWORK_DISABLED_MESSAGE)


def _clean_ws(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def _brief(text: Any, limit: int = 300) -> str:
    s = _clean_ws(text)
    if len(s) > limit:
        s = s[: limit - 1].rstrip() + "…"
    return s


def _deadline_from(timeout) -> float:
    try:
        t = float(timeout)
    except (TypeError, ValueError):
        t = 60.0
    if not (t > 0) or t == float("inf"):
        t = 60.0
    return time.monotonic() + t


def _remaining(deadline: float) -> float:
    return deadline - time.monotonic()


# ---------------------------------------------------------------------------
# 链接解析
# ---------------------------------------------------------------------------
_GITHUB_HOSTS = {"github.com", "www.github.com"}
_OWNER_RE = re.compile(r"^[A-Za-z0-9](?:[A-Za-z0-9-]{0,37}[A-Za-z0-9])?$")
_REPO_RE = re.compile(r"^(?=.*[A-Za-z0-9])[A-Za-z0-9._-]{1,100}$")
_BARE_HOST_RE = re.compile(r"^[A-Za-z0-9](?:[A-Za-z0-9.-]*[A-Za-z0-9])?(?::\d{1,5})?$")


def _strip_angle_brackets(text: str) -> str:
    if len(text) >= 2 and text.startswith("<") and text.endswith(">"):
        return text[1:-1].strip()
    return text


def _normalize_input_url(raw: Any) -> str:
    """规范化用户输入：允许省略协议（补 https://），仅接受 http/https，去掉 fragment。"""
    text = _strip_angle_brackets(str(raw or "").strip())
    if not text:
        raise WebMDError(
            "链接为空：请填写 http:// 或 https:// 开头的网页链接，或 https://github.com/owner/repo"
        )
    if any(ord(ch) < 0x20 or ord(ch) == 0x7F for ch in text):
        raise WebMDError("链接中包含控制字符或换行，请检查后重试。")
    if "://" not in text:
        head = text.split("/", 1)[0]
        if "." in head and _BARE_HOST_RE.match(head):
            text = "https://" + text
        else:
            raise WebMDError(
                f"不是有效的网页链接：{text[:120]}（仅支持 http/https 链接，例如 https://example.com/）"
            )
    try:
        parts = urlsplit(text)
    except ValueError as exc:
        raise WebMDError(f"不是有效的网页链接：{text[:120]}") from exc
    scheme = (parts.scheme or "").lower()
    if scheme not in ("http", "https"):
        raise WebMDError(
            f"不支持的链接协议：{scheme or '（空）'}（仅支持 http/https 网页链接）"
        )
    if not parts.hostname:
        raise WebMDError(f"不是有效的网页链接：{text[:120]}（缺少主机名）")
    if parts.username is not None or parts.password is not None:
        raise WebMDError("链接中不允许包含用户名或密码，请去掉后重试。")
    try:
        port = parts.port
    except ValueError as exc:
        raise WebMDError(f"不是有效的网页链接：端口不合法（{text[:120]}）") from exc
    netloc = parts.hostname
    if ":" in netloc and not netloc.startswith("["):
        netloc = f"[{netloc}]"
    if port is not None:
        netloc = f"{netloc}:{port}"
    path = parts.path or "/"
    return urlunsplit((scheme, netloc, path, parts.query, ""))


def _parse_github_url(url: Any) -> Optional[tuple[str, str, str, str]]:
    """内部解析：返回 (owner, repo, branch_hint, subpath)；非仓库页返回 None。

    subpath 为仓库内相对目录（不含分支）；branch_hint 为空表示用默认分支。
    仅接受根路径、可选的 ``.git`` 后缀，以及 ``/tree/<branch>[/<path>]``；
    ``/issues``、``/blob/...`` 等其它 GitHub 页面返回 None（按普通网页处理）。
    """
    raw = str(url or "").strip()
    if not raw:
        return None
    if "://" not in raw and re.match(r"^(?:www\.)?github\.com/", raw, re.I):
        raw = "https://" + raw
    try:
        parts = urlsplit(raw)
    except ValueError:
        return None
    scheme = (parts.scheme or "").lower()
    if scheme not in ("http", "https"):
        return None
    host = (parts.hostname or "").lower().rstrip(".")
    if host not in _GITHUB_HOSTS:
        return None
    if parts.username is not None or parts.password is not None:
        return None
    segs = [s for s in (parts.path or "").split("/") if s]
    if len(segs) < 2:
        return None
    owner = unquote(segs[0])
    repo = unquote(segs[1])
    if repo.lower().endswith(".git"):
        repo = repo[:-4]
    if not _OWNER_RE.match(owner) or not _REPO_RE.match(repo):
        return None
    if repo in (".", ".."):
        return None
    branch = ""
    subpath = ""
    if len(segs) >= 3:
        if segs[2].lower() != "tree" or len(segs) < 4:
            return None
        branch = unquote(segs[3])
        subpath = "/".join(unquote(s) for s in segs[4:])
        if not branch:
            return None
        if any(p in (".", "..") for p in subpath.split("/") if p):
            return None
    return owner, repo, branch, subpath


def is_github_repo_url(url: Any) -> Optional[tuple[str, str, str]]:
    """识别 GitHub 仓库链接，返回 (owner, repo, subpath)；不是仓库页返回 None。

    支持：https://github.com/owner/repo、末尾 .git、末尾 /、
    https://github.com/owner/repo/tree/<branch>[/<dir>/...]、省略协议的 github.com/...。
    ``subpath`` 为仓库内相对目录（不含分支；``/tree/main`` 时为 ''）。
    ``/issues``、``/pull/...``、``/blob/...`` 等非仓库首页不在此列。
    """
    parsed = _parse_github_url(url)
    if parsed is None:
        return None
    owner, repo, _branch, subpath = parsed
    return owner, repo, subpath


def _url_path(path: str) -> str:
    return "/".join(quote(seg, safe="") for seg in str(path or "").strip("/").split("/") if seg)


# ---------------------------------------------------------------------------
# SSRF 防护
# ---------------------------------------------------------------------------
def _ip_is_public(ip) -> bool:
    if isinstance(ip, ipaddress.IPv6Address) and ip.ipv4_mapped is not None:
        ip = ip.ipv4_mapped
    if (
        ip.is_private
        or ip.is_loopback
        or ip.is_link_local
        or ip.is_multicast
        or ip.is_reserved
        or ip.is_unspecified
    ):
        return False
    return bool(ip.is_global)


def _validate_public_url(url: str) -> str:
    """校验 URL：仅 http/https、无凭据、主机必须是公网地址（含 DNS 解析结果）。"""
    try:
        parts = urlsplit(url)
    except ValueError as exc:
        raise WebMDError("链接格式不合法，无法解析。") from exc
    scheme = (parts.scheme or "").lower()
    if scheme not in ("http", "https"):
        raise WebMDError(
            f"不支持的链接协议：{scheme or '（空）'}（仅支持 http/https 网页链接）"
        )
    host = (parts.hostname or "").strip().lower().rstrip(".")
    if not host:
        raise WebMDError("链接缺少主机名，无法抓取。")
    if parts.username is not None or parts.password is not None:
        raise WebMDError("链接中不允许包含用户名或密码，请去掉后重试。")
    try:
        port = parts.port
    except ValueError as exc:
        raise WebMDError("链接端口不合法，无法抓取。") from exc
    if _allow_private_for_test:  # 仅测试覆盖：跳过内网/回环拦截
        return url
    if (
        host == "localhost"
        or host.endswith(".localhost")
        or host.endswith(".local")
        or host.endswith(".internal")
    ):
        raise WebMDError(f"出于安全考虑，已拒绝访问本机或内网地址：{host}")
    ip = None
    try:
        ip = ipaddress.ip_address(host.strip("[]"))
    except ValueError:
        ip = None
    if ip is not None:
        if not _ip_is_public(ip):
            raise WebMDError(f"出于安全考虑，已拒绝访问本机或内网地址：{host}")
        return url
    try:
        infos = socket.getaddrinfo(
            host, port or (443 if scheme == "https" else 80), type=socket.SOCK_STREAM
        )
    except socket.gaierror as exc:
        raise WebMDError(f"无法解析域名：{host}（请检查链接拼写或网络连接）") from exc
    except OSError as exc:
        raise WebMDError(f"无法解析域名：{host}（{_brief(exc, 120)}）") from exc
    if not infos:
        raise WebMDError(f"无法解析域名：{host}（没有返回地址）")
    for info in infos:
        addr = str(info[4][0]).split("%")[0]
        try:
            resolved = ipaddress.ip_address(addr)
        except ValueError as exc:
            raise WebMDError(f"域名 {host} 解析到无法识别的地址，已拒绝访问。") from exc
        if not _ip_is_public(resolved):
            raise WebMDError(
                f"出于安全考虑，已拒绝访问本机或内网地址：{host}（解析为 {resolved}）"
            )
    return url


# ---------------------------------------------------------------------------
# HTTP 客户端（urllib / 重定向校验 / 取消 / 大小与时间上限）
# ---------------------------------------------------------------------------
@dataclass
class _HttpResponse:
    status: int
    headers: dict[str, str]
    body: bytes
    url: str


class _SafeRedirectHandler(HTTPRedirectHandler):
    """跟随重定向，但每个目标都重新做公网校验；跨主机重定向时去掉 Authorization。"""

    max_redirections = 6

    def __init__(self, cancel_event=None, log=None):
        super().__init__()
        self._cancel_event = cancel_event
        self._log = log

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        _check_cancel(self._cancel_event)
        full = urljoin(req.full_url, newurl)
        _validate_public_url(full)
        _emit(self._log, f"[联网] 重定向 → {full}")
        new = super().redirect_request(req, fp, code, msg, headers, newurl)
        if new is not None:
            old_host = (urlsplit(req.full_url).hostname or "").lower()
            new_host = (urlsplit(full).hostname or "").lower()
            if old_host != new_host:
                for mapping in (new.headers, new.unredirected_hdrs):
                    for key in list(mapping.keys()):
                        if key.lower() == "authorization":
                            del mapping[key]
        return new


def _network_error_text(url: str, reason: Any) -> str:
    text = str(reason or "")
    low = text.lower()
    host = urlsplit(url).hostname or url
    if (
        "getaddrinfo" in low
        or "name or service not known" in low
        or "nodename nor servname" in low
        or "temporary failure in name resolution" in low
        or "no address associated" in low
    ):
        return f"无法解析域名：{host}（请检查链接拼写或网络连接）"
    if "timed out" in low or "timeout" in low:
        return f"网络请求超时：{host}（请稍后重试或检查网络/代理设置）"
    if "certificate" in low or "ssl" in low:
        return f"HTTPS 证书校验失败：{host}（{_brief(text, 160)}）"
    if "refused" in low or "10061" in low or "connect call failed" in low:
        return f"连接被拒绝：{host}（目标网站未开放访问或端口不可用）"
    return f"网络请求失败：{host}（{_brief(text, 200) or type(reason).__name__}）"


def _limit_text(max_bytes: int) -> str:
    if max_bytes >= 1024 * 1024:
        return f"{max_bytes / (1024 * 1024):.0f} MB"
    if max_bytes >= 1024:
        return f"{max_bytes / 1024:.0f} KB"
    return f"{max_bytes} 字节"


def _http_get(
    url: str,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    headers: Optional[dict] = None,
    deadline: Optional[float] = None,
    max_bytes: Optional[int] = None,
    what: str = "请求",
) -> _HttpResponse:
    """GET 一个 http/https 公网地址；返回 ``_HttpResponse``（含 4xx/5xx，不抛 HTTP 状态异常）。

    这是唯一实际发起网络请求的函数：联网闸门、SSRF 校验、取消检查都在 socket 之前完成。
    """
    _require_network(network_allowed)
    _check_cancel(cancel_event)
    _validate_public_url(url)
    if deadline is None:
        deadline = time.monotonic() + 60.0
    if max_bytes is None:
        max_bytes = MAX_BYTES
    remaining = _remaining(deadline)
    if remaining <= 0:
        raise WebMDError("抓取超时：超过总时限，请稍后重试。")
    per_timeout = max(0.5, min(SOCKET_TIMEOUT, remaining))
    req_headers = {"User-Agent": _USER_AGENT, "Accept": "*/*"}
    if headers:
        for key, value in headers.items():
            req_headers[str(key)] = str(value)
    try:
        request = Request(url, headers=req_headers, method="GET")
    except ValueError as exc:
        raise WebMDError(f"链接格式不合法：{_brief(exc, 160)}") from exc
    opener = build_opener(_SafeRedirectHandler(cancel_event=cancel_event, log=log))
    _emit(log, f"[联网] {what}：GET {url}")
    try:
        response = opener.open(request, timeout=per_timeout)
    except HTTPError as exc:
        status = int(getattr(exc, "code", 0) or 0)
        hdrs = {
            str(k).lower(): str(v)
            for k, v in (getattr(exc, "headers", None) or {}).items()
        }
        body = b""
        try:
            body = exc.read(64 * 1024) or b""
        except Exception:  # noqa: BLE001
            body = b""
        finally:
            try:
                exc.close()
            except Exception:  # noqa: BLE001
                pass
        return _HttpResponse(
            status=status, headers=hdrs, body=body, url=str(getattr(exc, "url", url) or url)
        )
    except (
        URLError, TimeoutError, socket.timeout, OSError, ValueError,
        http.client.HTTPException,
    ) as exc:
        reason = getattr(exc, "reason", exc)
        raise WebMDError(_network_error_text(url, reason)) from exc
    try:
        status = int(getattr(response, "status", 0) or response.getcode() or 0)
        hdrs = {
            str(k).lower(): str(v) for k, v in (response.headers or {}).items()
        }
        final_url = str(response.geturl() or url)
        if 200 <= status < 300:
            length = str(hdrs.get("content-length", "")).strip()
            if length.isdigit() and int(length) > max_bytes:
                raise WebMDError(
                    f"内容超过 {_limit_text(max_bytes)} 上限，已中止下载。"
                )
        chunks: list[bytes] = []
        total = 0
        while True:
            _check_cancel(cancel_event)
            if _remaining(deadline) <= 0:
                raise WebMDError("抓取超时：超过总时限，请稍后重试。")
            chunk = response.read(CHUNK_SIZE)
            if not chunk:
                break
            total += len(chunk)
            if total > max_bytes:
                raise WebMDError(
                    f"内容超过 {_limit_text(max_bytes)} 上限，已中止下载。"
                )
            chunks.append(chunk)
        return _HttpResponse(
            status=status, headers=hdrs, body=b"".join(chunks), url=final_url
        )
    except (
        TimeoutError, socket.timeout, OSError, ValueError, http.client.HTTPException,
    ) as exc:
        raise WebMDError(_network_error_text(url, exc)) from exc
    finally:
        try:
            response.close()
        except Exception:  # noqa: BLE001
            pass


def _http_status_text(resp: _HttpResponse, what: str = "抓取网页") -> str:
    mapping = {
        400: "请求无效",
        401: "需要登录或认证",
        403: "网站拒绝访问（可能需要登录，或触发了访问频率限制）",
        404: "页面不存在",
        410: "页面已删除",
        429: "请求过于频繁，请稍后重试",
        500: "服务器内部错误",
        502: "网关错误",
        503: "服务暂不可用",
        504: "网关超时",
    }
    desc = mapping.get(resp.status, "请求失败")
    return f"{what}失败：HTTP {resp.status}（{desc}）：{resp.url}"


# ---------------------------------------------------------------------------
# 编码 / HTML 解析
# ---------------------------------------------------------------------------
def _charset_from_content_type(value: str) -> str:
    m = re.search(r"charset\s*=\s*[\"']?([A-Za-z0-9._-]+)", str(value or ""), re.I)
    return m.group(1).lower() if m else ""


def _sniff_meta_charset(data: bytes) -> str:
    m = re.search(
        br"<meta[^>]+charset\s*=\s*[\"']?\s*([A-Za-z0-9._-]+)", data[:8192], re.I
    )
    if m:
        try:
            return m.group(1).decode("ascii").lower()
        except UnicodeDecodeError:
            return ""
    return ""


def _try_decode(data: bytes, encoding: str) -> Optional[str]:
    if not encoding:
        return None
    try:
        codecs.lookup(encoding)
    except LookupError:
        return None
    try:
        return data.decode(encoding)
    except (UnicodeDecodeError, LookupError):
        return None


def _decode_bytes(data: bytes, declared: str = "", *, sniff_html: bool = False) -> tuple[str, str]:
    candidates: list[str] = []
    if declared:
        candidates.append(declared)
    if sniff_html:
        meta = _sniff_meta_charset(data)
        if meta:
            candidates.append(meta)
    candidates.append("utf-8-sig")
    for enc in candidates:
        text = _try_decode(data, enc)
        if text is not None:
            return text.lstrip("\ufeff"), enc
    # apparent encoding（charset_normalizer 是 requests 的依赖，venv 里通常已有；没有则跳过）
    try:
        from charset_normalizer import from_bytes  # type: ignore

        best = from_bytes(data).best()
        if best is not None:
            text = str(best)
            if text:
                return text.lstrip("\ufeff"), str(best.encoding or "apparent")
    except Exception:  # noqa: BLE001 - 可选依赖
        pass
    for enc in ("gb18030", "utf-8"):
        text = _try_decode(data, enc)
        if text is not None:
            return text.lstrip("\ufeff"), enc
    return data.decode("utf-8", errors="replace").lstrip("\ufeff"), "utf-8(replace)"


def _decode_html(data: bytes, content_type: str) -> tuple[str, str]:
    declared = _charset_from_content_type(content_type)
    return _decode_bytes(data, declared, sniff_html=True)


class _TitleParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self._in_title = False
        self._title_done = False
        self._title_parts: list[str] = []
        self._in_h1 = False
        self._h1_done = False
        self._h1_parts: list[str] = []

    def handle_starttag(self, tag, attrs):
        tag = (tag or "").lower()
        if tag == "title" and not self._title_done:
            self._in_title = True
        elif tag == "h1" and not self._h1_done and not self._in_h1:
            self._in_h1 = True

    def handle_startendtag(self, tag, attrs):
        # 自闭合标签不影响标题文本
        return

    def handle_endtag(self, tag):
        tag = (tag or "").lower()
        if tag == "title" and self._in_title:
            self._in_title = False
            self._title_done = True
        elif tag == "h1" and self._in_h1:
            self._in_h1 = False
            self._h1_done = True

    def handle_data(self, data):
        if self._in_title:
            self._title_parts.append(data)
        elif self._in_h1 and not self._h1_done:
            self._h1_parts.append(data)

    @property
    def title_text(self) -> str:
        return _clean_ws("".join(self._title_parts))

    @property
    def h1_text(self) -> str:
        return _clean_ws("".join(self._h1_parts))


def _extract_title_from_html(html_text: str) -> str:
    parser = _TitleParser()
    try:
        parser.feed(html_text)
        parser.close()
    except Exception:  # noqa: BLE001 - 畸形 HTML 尽量取已解析部分
        pass
    title = parser.title_text or parser.h1_text
    if len(title) > MAX_TITLE_CHARS:
        title = title[:MAX_TITLE_CHARS].rstrip()
    return title


class _SimpleTextParser(HTMLParser):
    """MarkItDown 不可用/输出为空时的兜底：去除 script/style 的纯文本（保留基本结构符号）。"""

    _SKIP = {"script", "style"}
    _BLOCK = {
        "p", "div", "section", "article", "header", "footer", "main", "nav", "aside",
        "ul", "ol", "li", "table", "thead", "tbody", "tfoot", "tr", "blockquote", "pre",
        "hr", "form", "fieldset", "figure", "figcaption", "dl", "dt", "dd", "address",
        "center",
    }

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self._parts: list[str] = []
        self._skip_depth = 0

    def handle_starttag(self, tag, attrs):
        tag = (tag or "").lower()
        if tag in self._SKIP:
            self._skip_depth += 1
            return
        if self._skip_depth:
            return
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._parts.append("\n\n" + "#" * int(tag[1]) + " ")
        elif tag == "li":
            self._parts.append("\n- ")
        elif tag == "tr":
            self._parts.append("\n| ")
        elif tag in ("td", "th"):
            if (
                self._parts
                and not self._parts[-1].endswith("\n")
                and not self._parts[-1].endswith("| ")
            ):
                self._parts.append(" | ")
        elif tag == "br":
            self._parts.append("\n")
        elif tag in self._BLOCK:
            self._parts.append("\n\n")
        elif tag == "img":
            alt = _clean_ws(dict(attrs).get("alt") or "")
            if alt:
                self._parts.append(f"![{alt}]")

    def handle_startendtag(self, tag, attrs):
        tag = (tag or "").lower()
        if tag in ("br", "hr"):
            self.handle_starttag(tag, attrs)
            return
        if tag == "img":
            self.handle_starttag(tag, attrs)

    def handle_endtag(self, tag):
        tag = (tag or "").lower()
        if tag in self._SKIP:
            if self._skip_depth:
                self._skip_depth -= 1
            return
        if self._skip_depth:
            return
        if tag == "tr":
            self._parts.append(" |\n")
        elif tag in (
            "h1", "h2", "h3", "h4", "h5", "h6", "li", "blockquote", "pre", "p",
            "div", "section", "article", "header", "footer", "main", "nav", "aside",
            "table", "ul", "ol",
        ):
            self._parts.append("\n")

    def handle_data(self, data):
        if self._skip_depth:
            return
        text = re.sub(r"\s+", " ", str(data or ""))
        if text.strip():
            self._parts.append(text)

    def text(self) -> str:
        raw = "".join(self._parts).replace("\r\n", "\n").replace("\r", "\n")
        out: list[str] = []
        blank = False
        for line in raw.split("\n"):
            line = line.strip()
            if line:
                out.append(line)
                blank = False
            elif out and not blank:
                out.append("")
                blank = True
        return "\n".join(out).strip()


def _simple_html_text(html_text: str) -> str:
    parser = _SimpleTextParser()
    try:
        parser.feed(html_text)
        parser.close()
        text = parser.text()
        if text:
            return text
    except Exception:  # noqa: BLE001
        pass
    stripped = re.sub(
        r"(?is)<(script|style)\b[^>]*>.*?</\1\s*>", " ", str(html_text or "")
    )
    stripped = re.sub(r"(?s)<[^>]+>", " ", stripped)
    return _clean_ws(html_lib.unescape(stripped))


def _markitdown_local(path: Path) -> str:
    """只使用 MarkItDown 的本地文件接口；禁用插件，不传 LLM。"""
    from markitdown import MarkItDown

    try:
        converter = MarkItDown(enable_plugins=False)
    except TypeError:
        converter = MarkItDown()
    local = getattr(converter, "convert_local", None)
    if callable(local):
        result = local(str(path), file_extension=".html")
    else:  # 极旧版本兜底：本地字节流（不是 URL 字符串）
        try:
            from markitdown import StreamInfo

            stream_info = StreamInfo(extension=".html", mimetype="text/html", charset="utf-8")
        except Exception:  # noqa: BLE001
            stream_info = None
        result = converter.convert_stream(
            io.BytesIO(path.read_bytes()), stream_info=stream_info, file_extension=".html"
        )
    text = getattr(result, "markdown", None)
    if text is None:
        text = getattr(result, "text_content", None)
    return str(text or "")


def _convert_html_to_markdown(
    html_text: str,
    *,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
) -> tuple[str, list[str]]:
    """HTML 字符串 → Markdown（临时文件写项目 tmp/，结束后删除）。"""
    notes: list[str] = []
    _check_cancel(cancel_event)
    tmp_dir = Path(TMP_DIR)
    try:
        tmp_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise WebMDError(f"无法创建临时目录：{tmp_dir}（{exc}）") from exc
    tmp_path = tmp_dir / f"webmd_{uuid.uuid4().hex}.html"
    try:
        try:
            tmp_path.write_text(html_text, encoding="utf-8", newline="\n")
        except OSError as exc:
            raise WebMDError(f"无法写入临时 HTML 文件：{exc}") from exc
        md_text = ""
        md_error = ""
        try:
            md_text = _markitdown_local(tmp_path)
        except Exception as exc:  # noqa: BLE001 - 缺依赖/转换异常都走兜底
            md_error = _brief(exc, 300) or type(exc).__name__
            _emit(log, f"[提示] MarkItDown 转换失败（{md_error}），改用简单 HTML 文本提取。")
        _check_cancel(cancel_event)
        if md_text and md_text.strip():
            notes.append("正文由 MarkItDown 从本地 HTML 文件转换（enable_plugins=False，未使用 LLM）")
            return md_text.strip() + "\n", notes
        body = _simple_html_text(html_text)
        if body.strip():
            notes.append("MarkItDown 输出为空，已回退为去除 script/style 的简单 HTML 文本提取")
            if md_error:
                notes.append(f"MarkItDown 错误：{md_error}")
            _emit(log, "[提示] MarkItDown 输出为空，已回退为简单 HTML 文本提取。")
            return body.strip() + "\n", notes
        if md_error:
            raise WebMDError(f"HTML 转 Markdown 失败：{md_error}")
        return "", notes
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass


def _extract_github_main(html_text: str) -> str:
    """GitHub 回退页：尽量取 <main> 内容，去掉站点级导航/页脚；失败则用整页 HTML。"""
    try:
        from lxml import html as lxml_html  # type: ignore

        doc = lxml_html.fromstring(html_text)
        mains = doc.xpath("//main")
        if mains:
            frag = lxml_html.tostring(mains[0], encoding="unicode")
            if frag.strip():
                return frag
    except Exception:  # noqa: BLE001 - lxml 缺失/解析失败都回退整页
        pass
    m = re.search(r"(?is)<main\b[^>]*>(.*?)</main\s*>", html_text)
    if m:
        return "<main>" + m.group(1) + "</main>"
    return html_text


def _extract_github_readme_html(html_text: str) -> str:
    """GitHub 回退页：尽量取 README 的 <article class="markdown-body">；找不到返回空串。"""
    try:
        from lxml import html as lxml_html  # type: ignore

        doc = lxml_html.fromstring(html_text)
        arts = doc.xpath(
            "//article[contains(concat(' ', normalize-space(@class), ' '), ' markdown-body ')]"
        )
        if not arts:
            arts = doc.xpath("//article")
        if arts:
            frag = lxml_html.tostring(arts[0], encoding="unicode")
            if frag.strip():
                return frag
    except Exception:  # noqa: BLE001
        pass
    m = re.search(
        r"(?is)<article\b[^>]*class=[\"'][^\"']*markdown-body[^\"']*[\"'][^>]*>(.*?)</article\s*>",
        html_text,
    )
    if not m:
        m = re.search(r"(?is)<article\b[^>]*>(.*?)</article\s*>", html_text)
    if m:
        return "<article>" + m.group(1) + "</article>"
    return ""


def _find_mapping_with_keys(root: Any, keys: tuple, max_depth: int = 6) -> Optional[dict]:
    """在嵌套 JSON 里广度优先找“包含全部 keys 的 dict”（限深限量，失败返回 None）。"""
    from collections import deque

    try:
        queue = deque([(root, 0)])
        visited = 0
        while queue:
            node, depth = queue.popleft()
            visited += 1
            if visited > 20000:
                break
            if isinstance(node, dict):
                if all(k in node for k in keys):
                    return node
                if depth < max_depth:
                    for value in node.values():
                        if isinstance(value, (dict, list)):
                            queue.append((value, depth + 1))
            elif isinstance(node, list) and depth < max_depth:
                for value in node:
                    if isinstance(value, (dict, list)):
                        queue.append((value, depth + 1))
    except Exception:  # noqa: BLE001
        pass
    return None


def _extract_github_embedded(html_text: str) -> dict:
    """GitHub 回退页：尽力从网页内嵌 JSON 取侧栏信息与顶层文件条目（失败返回 {}）。

    仅作为 API 限流时的补充；GitHub 页面结构变化时自动退化为纯 HTML→Markdown。
    """
    info: dict = {}
    try:
        scripts = re.findall(
            r"(?is)<script[^>]*type=[\"']application/json[\"'][^>]*>(.*?)</script\s*>",
            html_text,
        )
    except Exception:  # noqa: BLE001
        return info
    payload = None
    parsed_scripts: list[Any] = []
    for raw in scripts:
        try:
            data = json.loads(raw)
        except Exception:  # noqa: BLE001
            continue
        parsed_scripts.append(data)
        if isinstance(data, dict):
            candidate = data.get("payload")
            if isinstance(candidate, dict) and (
                "sidebarAbout" in candidate
                or "codeViewRepoRoute" in candidate
                or "codeViewLayoutRoute" in candidate
            ):
                payload = candidate
                break
    if payload is None:
        for data in parsed_scripts:
            if isinstance(data, dict) and (
                "sidebarAbout" in data or "codeViewRepoRoute" in data
            ):
                payload = data
                break
    if not isinstance(payload, dict):
        return info

    sa = payload.get("sidebarAbout")
    if not isinstance(sa, dict):
        sa = _find_mapping_with_keys(payload, ("stargazerCount", "forksCount", "repoName")) or {}
    repo_info: dict = {}
    layout = payload.get("codeViewLayoutRoute")
    if isinstance(layout, dict) and isinstance(layout.get("repo"), dict):
        repo_info = layout["repo"]
    if not repo_info:
        repo_info = _find_mapping_with_keys(payload, ("defaultBranch", "name", "ownerLogin")) or {}
    tree_items: list = []
    route = payload.get("codeViewRepoRoute")
    if isinstance(route, dict):
        tree = route.get("tree")
        if isinstance(tree, dict) and isinstance(tree.get("items"), list):
            tree_items = tree["items"]
    if not tree_items:
        tree_found = _find_mapping_with_keys(payload, ("items", "totalCount"))
        if tree_found and isinstance(tree_found.get("items"), list):
            tree_items = tree_found["items"]

    if sa:
        info["description"] = str(sa.get("description") or "").strip()
        for key in ("stargazerCount", "watcherCount", "forksCount"):
            value = sa.get(key)
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                info[key] = int(value)
        topics = sa.get("topics")
        info["topics"] = (
            [str(t).strip() for t in topics if str(t).strip()]
            if isinstance(topics, list)
            else []
        )
        license_info = None
        sa_repo = sa.get("repo") if isinstance(sa.get("repo"), dict) else {}
        candidates = (
            sa_repo.get("license"),
            sa.get("license"),
            repo_info.get("licenseInfo"),
            repo_info.get("license"),
        )
        for cand in candidates:
            if isinstance(cand, dict):
                spdx = str(cand.get("spdxId") or cand.get("spdx_id") or "").strip()
                name = str(cand.get("name") or "").strip()
                if spdx.upper() == "NOASSERTION":
                    spdx = ""
                if spdx or name:
                    license_info = {"spdx": spdx, "name": name}
                    break
        info["license"] = license_info
    if repo_info:
        info["default_branch"] = str(repo_info.get("defaultBranch") or "").strip()
        info["archived"] = bool(repo_info.get("isArchived"))
        info["fork"] = bool(repo_info.get("isFork"))
    if tree_items:
        cleaned: list[dict] = []
        for item in tree_items:
            if not isinstance(item, dict):
                continue
            path = str(item.get("path") or item.get("name") or "").strip("/")
            if not path:
                continue
            cleaned.append(
                {
                    "path": path,
                    "content_type": str(item.get("contentType") or item.get("type") or ""),
                }
            )
        info["items"] = cleaned
    info["_has_sidebar"] = bool(sa)
    info["_has_repo"] = bool(repo_info)
    info["_has_tree"] = bool(tree_items)
    if not (info["_has_sidebar"] or info["_has_repo"] or info["_has_tree"]):
        return {}
    return info


# ---------------------------------------------------------------------------
# 文件名 / 原子写
# ---------------------------------------------------------------------------
_INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f\x7f]')
_WS_RE = re.compile(r"\s+")
_WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def sanitize_filename(title: str, max_len: int = 80) -> str:
    """清洗为 Windows 安全文件名：非法/控制字符→_，去首尾空格和点，最长 max_len。"""
    s = _INVALID_FILENAME_RE.sub("_", str(title or ""))
    s = _WS_RE.sub(" ", s).strip(" .")
    if len(s) > max_len:
        s = s[:max_len].rstrip(" .")
    if not s:
        s = "网页"
    if s.upper() in _WINDOWS_RESERVED_NAMES or s.split(".")[0].strip().upper() in _WINDOWS_RESERVED_NAMES:
        s = ("_" + s)[:max_len].rstrip(" .") or "_"
    return s


def _reserve_unique_path(out_dir: Path, stem: str, ext: str = ".md") -> Path:
    """独占创建占位文件，保证不覆盖已有文件；重名依次加 ' (1)'、' (2)' …"""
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
            raise WebMDError(f"无法在输出目录创建文件（{candidate}）：{exc}") from exc
        try:
            os.close(fd)
        except OSError:
            pass
        return candidate


def _write_markdown_atomic(out_dir, stem: str, content: str) -> Path:
    """原子写 Markdown：同目录 .tmp → fsync → 独占占位最终名 → os.replace → 回读校验。"""
    out_dir = Path(out_dir)
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise WebMDError(f"无法创建输出目录：{out_dir}（{exc}）") from exc
    if not isinstance(content, str) or not content.strip():
        raise WebMDError("没有可写入的 Markdown 内容。")
    tmp = out_dir / f".webmd_{uuid.uuid4().hex}.tmp"
    final: Optional[Path] = None
    success = False
    try:
        try:
            with open(tmp, "w", encoding="utf-8", newline="\n") as handle:
                handle.write(content)
                handle.flush()
                try:
                    os.fsync(handle.fileno())
                except OSError:
                    pass
        except OSError as exc:
            raise WebMDError(f"写入 Markdown 失败：{exc}") from exc
        final = _reserve_unique_path(out_dir, stem, ".md")
        try:
            os.replace(tmp, final)
        except OSError as exc:
            raise WebMDError(f"写入 Markdown 失败：{exc}") from exc
        try:
            written = final.read_text(encoding="utf-8")
        except OSError as exc:
            raise WebMDError(f"写入校验失败：无法回读 {final}（{exc}）") from exc
        if not written.strip():
            raise WebMDError("写入校验失败：Markdown 产物为空。")
        if written != content:
            raise WebMDError("写入校验失败：Markdown 内容与预期不一致。")
        success = True
        return final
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
# 普通网页
# ---------------------------------------------------------------------------
def _fetch_html_document(
    url: str,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    deadline: Optional[float] = None,
) -> tuple[str, str]:
    """抓取一个 HTML 页面并解码，返回 (html_text, final_url)。"""
    _require_network(network_allowed)
    _check_cancel(cancel_event)
    headers = {
        "User-Agent": _BROWSER_USER_AGENT,
        "Accept": "text/html,application/xhtml+xml;q=0.9,*/*;q=0.2",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    }
    resp = _http_get(
        url,
        network_allowed=network_allowed,
        log=log,
        cancel_event=cancel_event,
        headers=headers,
        deadline=deadline,
        what="网页 HTML",
    )
    if not (200 <= resp.status < 300):
        raise WebMDError(_http_status_text(resp, "抓取网页"))
    mime = (resp.headers.get("content-type", "").split(";")[0] or "").strip().lower()
    if mime and mime not in ("text/html", "application/xhtml+xml"):
        raise WebMDError(
            f"该链接返回的不是 HTML 网页（Content-Type: {mime}），无法按网页转换。"
        )
    html_text, _enc = _decode_html(resp.body, resp.headers.get("content-type", ""))
    if not html_text.strip():
        raise WebMDError("网页返回了空内容，无法转换。")
    return html_text, resp.url


def _compose_web_markdown(title: str, url: str, body: str, stamp: str) -> str:
    body = body.strip()
    meta = f"> 来源：{url}\n> 抓取时间：{stamp}"
    first = ""
    for line in body.splitlines():
        if line.strip():
            first = line.strip()
            break
    if first == f"# {title}".strip():
        # 正文已以同名一级标题开头，避免重复
        return f"{meta}\n\n{body}\n"
    return f"# {title}\n\n{meta}\n\n{body}\n"


def _web_page_to_markdown(
    url: str,
    out_dir,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    timeout: float = 60,
) -> dict:
    _require_network(network_allowed)
    _check_cancel(cancel_event)
    normalized = _normalize_input_url(url)
    deadline = _deadline_from(timeout)
    _emit(log, f"[联网] 普通网页抓取：{normalized}")
    html_text, final_url = _fetch_html_document(
        normalized,
        network_allowed=network_allowed,
        log=log,
        cancel_event=cancel_event,
        deadline=deadline,
    )
    _check_cancel(cancel_event)
    page_title = _extract_title_from_html(html_text)
    title = page_title or (urlsplit(final_url).hostname or "网页")
    title = _clean_ws(title)[:MAX_TITLE_CHARS].rstrip() or "网页"
    body, conv_notes = _convert_html_to_markdown(
        html_text, log=log, cancel_event=cancel_event
    )
    _check_cancel(cancel_event)
    if not body.strip():
        raise WebMDError(
            "未能从该网页提取到有效文本（可能是纯脚本动态渲染的页面）。"
            "可尝试在浏览器中打开后另存为 HTML 再转换。"
        )
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    markdown = _compose_web_markdown(title, final_url, body, stamp)
    stem = sanitize_filename(title)
    path = _write_markdown_atomic(Path(out_dir), stem, markdown)
    notes = list(conv_notes)
    notes.append("普通网页：未删除导航/页脚/侧栏等页面文字，仅由转换器忽略 script/style 等非正文内容")
    _emit(log, f"[完成] 已保存 Markdown：{path}（{len(markdown)} 字符）")
    return {
        "path": str(path),
        "title": title,
        "kind": "web",
        "url": final_url,
        "chars": len(markdown),
        "notes": notes,
    }


# ---------------------------------------------------------------------------
# GitHub API / README / 文件树 / Release
# ---------------------------------------------------------------------------
def _api_url(path: str) -> str:
    return GITHUB_API_BASE.rstrip("/") + path


def _github_api_headers(accept: str = "application/vnd.github+json") -> dict:
    """GitHub API 请求头。GITHUB_TOKEN 只放在内存里的 Authorization 头，绝不记录。"""
    headers = {
        "User-Agent": _USER_AGENT,
        "Accept": accept,
        "X-GitHub-Api-Version": "2022-11-28",
    }
    token = (os.environ.get("GITHUB_TOKEN") or "").strip()
    if token:
        headers["Authorization"] = f"Bearer {token}"
    return headers


def _rate_limit_hint(resp: _HttpResponse) -> str:
    remaining = str(resp.headers.get("x-ratelimit-remaining", "")).strip()
    if remaining != "0":
        return ""
    hint = "未认证请求每小时最多 60 次"
    reset = str(resp.headers.get("x-ratelimit-reset", "")).strip()
    if reset.isdigit():
        try:
            when = datetime.fromtimestamp(int(reset)).strftime("%Y-%m-%d %H:%M")
            hint += f"，配额预计在 {when} 重置"
        except (OverflowError, OSError, ValueError):
            pass
    return hint


def _api_error_message(resp: _HttpResponse) -> str:
    try:
        payload = json.loads(resp.body.decode("utf-8", "replace"))
        if isinstance(payload, dict):
            return _brief(payload.get("message") or "", 160)
    except Exception:  # noqa: BLE001
        pass
    return ""


def _api_get_json(
    path: str,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    deadline: Optional[float] = None,
    what: str = "GitHub API",
) -> tuple[Any, _HttpResponse]:
    """GET GitHub API JSON；200 返回 (data, resp)，其余抛 _GitHubApiProblem。"""
    url = _api_url(path)
    resp = _http_get(
        url,
        network_allowed=network_allowed,
        log=log,
        cancel_event=cancel_event,
        headers=_github_api_headers(),
        deadline=deadline,
        what=what,
    )
    status = resp.status
    if status == 200:
        _check_cancel(cancel_event)
        try:
            return json.loads(resp.body.decode("utf-8")), resp
        except Exception as exc:  # noqa: BLE001
            raise _GitHubApiProblem("GitHub API 返回了无法解析的数据") from exc
    server_msg = _api_error_message(resp)
    if status == 404:
        raise _GitHubApiProblem(
            "GitHub API 返回 HTTP 404（资源不存在）", status=404, not_found=True
        )
    if status in (403, 429):
        hint = _rate_limit_hint(resp)
        is_rate = status == 429 or "rate limit" in server_msg.lower() or bool(hint)
        if is_rate:
            code = f"HTTP {status}" + ("（限流）" if status == 403 else "（请求过于频繁）")
            msg = f"GitHub API 限流：{code}"
            if hint:
                msg += f"，{hint}"
            raise _GitHubApiProblem(msg, status=status, rate_limited=True)
        msg = f"GitHub API 拒绝访问（HTTP {status}）"
        if server_msg:
            msg += f"：{server_msg}"
        raise _GitHubApiProblem(msg, status=status)
    msg = f"GitHub API 返回 HTTP {status}"
    if server_msg:
        msg += f"（{server_msg}）"
    raise _GitHubApiProblem(msg, status=status)


def _format_github_time(value: Any) -> str:
    if not value:
        return "—"
    text = str(value).strip()
    try:
        dt = datetime.strptime(text, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)
        return dt.strftime("%Y-%m-%d %H:%M UTC")
    except ValueError:
        return text


def _md_cell(value: Any) -> str:
    return _clean_ws(value).replace("|", "\\|")


def _license_text(value: Any) -> str:
    if not isinstance(value, dict):
        return "未声明"
    spdx = str(value.get("spdx_id") or "").strip()
    name = str(value.get("name") or "").strip()
    if spdx and spdx.upper() != "NOASSERTION":
        return spdx
    if name:
        return name + ("（SPDX 未识别）" if spdx.upper() == "NOASSERTION" else "")
    return "未声明"


def _format_size(value: Any) -> str:
    if value is None:
        return "—"
    try:
        n = int(value)
    except (TypeError, ValueError):
        return "—"
    if n < 1024:
        return f"{n} B"
    if n < 1024 * 1024:
        return f"{n / 1024:.1f} KB"
    if n < 1024 * 1024 * 1024:
        return f"{n / (1024 * 1024):.1f} MB"
    return f"{n / (1024 * 1024 * 1024):.1f} GB"


_MARKDOWN_EXTS = {".md", ".markdown", ".mdown", ".mkd", ".mkdn", ".mdwn", ".mdx"}


def _truncate_readme(text: str, notes: list[str]) -> str:
    t = str(text or "").strip()
    if len(t) > MAX_README_CHARS:
        t = (
            t[:MAX_README_CHARS].rstrip()
            + f"\n\n> （README 过长，已截断，仅保留前 {MAX_README_CHARS} 字符）"
        )
        notes.append(f"README 超过 {MAX_README_CHARS} 字符，已截断")
    return t


def _fetch_readme_markdown(
    owner: str,
    repo: str,
    ref: str,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    deadline: Optional[float] = None,
) -> tuple[str, list[str]]:
    """获取 README：Markdown 原样嵌入；非 Markdown 优先用 GitHub 渲染 HTML 转 MD。"""
    notes: list[str] = []
    repo_path = f"/repos/{quote(owner, safe='')}/{quote(repo, safe='')}"
    query = f"?ref={quote(ref, safe='')}" if ref else ""
    url = _api_url(f"{repo_path}/readme{query}")
    try:
        data, _resp = _api_get_json(
            f"{repo_path}/readme{query}",
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            deadline=deadline,
            what="GitHub README 信息",
        )
    except _GitHubApiProblem as exc:
        if exc.not_found:
            notes.append("README：GitHub API 返回 404（仓库没有 README 或无法访问）")
            return "（未找到 README 文件）", notes
        notes.append(f"README 获取失败：{exc.message}")
        return f"（README 获取失败：{_md_cell(exc.message)}）", notes
    except WebMDError as exc:
        notes.append(f"README 获取失败：{exc}")
        return f"（README 获取失败：{_md_cell(exc)}）", notes
    if not isinstance(data, dict):
        notes.append("README 获取失败：GitHub API 返回格式异常")
        return "（README 获取失败：GitHub API 返回格式异常）", notes

    name = str(data.get("name") or data.get("path") or "README.md")
    path_in_repo = str(data.get("path") or name).lstrip("/")
    ext = Path(name).suffix.lower()
    content_b64 = str(data.get("content") or "")
    encoding = str(data.get("encoding") or "").lower()
    raw_bytes: Optional[bytes] = None
    if content_b64 and encoding == "base64":
        try:
            raw_bytes = base64.b64decode(content_b64)
        except Exception:  # noqa: BLE001
            raw_bytes = None
    raw_error = ""
    if raw_bytes is None:
        download_url = str(data.get("download_url") or "").strip()
        raw_url = download_url or (
            f"{RAW_GITHUB_BASE.rstrip('/')}/{owner}/{repo}/"
            f"{quote(ref or 'HEAD', safe='')}/{quote(path_in_repo, safe='/')}"
        )
        try:
            raw_resp = _http_get(
                raw_url,
                network_allowed=network_allowed,
                log=log,
                cancel_event=cancel_event,
                headers={"Accept": "*/*", "User-Agent": _USER_AGENT},
                deadline=deadline,
                what="README 原文",
            )
            if raw_resp.status == 200 and raw_resp.body:
                raw_bytes = raw_resp.body
                notes.append("README 原文通过 raw.githubusercontent.com 获取")
            else:
                raw_error = _http_status_text(raw_resp, "获取 README 原文")
        except WebMDError as exc:
            raw_error = str(exc)

    text = ""
    if raw_bytes is not None:
        text, _enc = _decode_bytes(raw_bytes)
    if ext in _MARKDOWN_EXTS and text.strip():
        notes.append(f"README（{name}）按 Markdown 原文嵌入")
        return _truncate_readme(text, notes), notes

    # 非 Markdown，或原文未取到：尝试 GitHub 渲染出的 HTML
    rendered_error = ""
    try:
        rendered = _http_get(
            url,
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            headers=_github_api_headers("application/vnd.github.html+json"),
            deadline=deadline,
            what="GitHub README 渲染页",
        )
        if rendered.status == 200 and rendered.body.strip():
            html_text = rendered.body.decode("utf-8", errors="replace")
            body, _conv_notes = _convert_html_to_markdown(
                html_text, log=log, cancel_event=cancel_event
            )
            if body.strip():
                notes.append(
                    f"README（{name}）不是 Markdown，已用 GitHub 渲染的 HTML 转成 Markdown"
                )
                return _truncate_readme(body, notes), notes
            rendered_error = "GitHub 渲染结果为空"
        else:
            rendered_error = _http_status_text(rendered, "获取 README 渲染页")
    except WebMDError as exc:
        rendered_error = str(exc)

    if text.strip():
        fence = "````" if "```" in text else "```"
        detail = rendered_error or "未知原因"
        notes.append(
            f"README（{name}）不是 Markdown，GitHub 渲染失败，已按纯文本代码块嵌入：{detail}"
        )
        return _truncate_readme(f"{fence}text\n{text.strip()}\n{fence}", notes), notes

    detail = raw_error or rendered_error or "未知原因"
    notes.append(f"README 获取失败：{detail}")
    return f"（README 获取失败：{_md_cell(_brief(detail, 200))}）", notes


def _tree_lines(rows: list[list[str]], *, prefix: str, truncated: bool, skipped_deep: int,
                api_truncated: bool, full_total: int) -> list[str]:
    lines = ["| 名称 | 类型 | 大小 |", "|---|---|---|"]
    if not rows:
        lines.append("")
        if prefix:
            lines.append(f"（目录 `{prefix}` 为空或不存在）")
        else:
            lines.append("（仓库为空，或没有可列出的文件）")
        return lines
    for path, _rel, _etype, type_label, size in rows:
        lines.append(f"| {_md_cell(path)} | {type_label} | {size} |")
    lines.append("")
    if truncated:
        bits: list[str] = []
        if full_total > MAX_TREE_ROWS:
            bits.append(f"仅显示前 {MAX_TREE_ROWS} 项")
        if skipped_deep > 0:
            bits.append(f"超过 {MAX_TREE_DEPTH} 层的 {skipped_deep} 项未展开")
        if api_truncated:
            bits.append("GitHub 返回的树本身已被截断（仓库过大）")
        lines.append("> 已截断：" + "；".join(bits) + "。")
    if prefix:
        lines.append(f"> 说明：仅列出 `{prefix}` 目录下最多 {MAX_TREE_DEPTH} 层的内容。")
    return lines


def _fetch_tree_markdown(
    owner: str,
    repo: str,
    ref: str,
    subpath: str,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    deadline: Optional[float] = None,
) -> tuple[str, list[str]]:
    """文件列表表格：优先 git/trees?recursive=1（深度/行数受限），失败回退 contents 顶层。"""
    notes: list[str] = []
    repo_path = f"/repos/{quote(owner, safe='')}/{quote(repo, safe='')}"
    prefix = str(subpath or "").strip("/")
    ref_q = quote(ref, safe="") if ref else "HEAD"
    tree_problem = ""
    try:
        data, _resp = _api_get_json(
            f"{repo_path}/git/trees/{ref_q}?recursive=1",
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            deadline=deadline,
            what="GitHub 文件树",
        )
        entries = data.get("tree") if isinstance(data, dict) else None
        if not isinstance(entries, list):
            raise _GitHubApiProblem("git/trees 返回格式异常")
        api_truncated = bool(data.get("truncated"))
        dirs = {
            str(item.get("path") or "")
            for item in entries
            if isinstance(item, dict) and item.get("type") == "tree"
        }
        rows: list[list[str]] = []
        skipped_deep = 0
        total_matching = 0
        for item in entries:
            if not isinstance(item, dict):
                continue
            full_path = str(item.get("path") or "").strip("/")
            if not full_path:
                continue
            if prefix and not (full_path == prefix or full_path.startswith(prefix + "/")):
                continue
            rel = full_path[len(prefix):].lstrip("/") if prefix else full_path
            if not rel:
                continue
            total_matching += 1
            depth = rel.count("/") + 1
            if depth > MAX_TREE_DEPTH:
                skipped_deep += 1
                continue
            etype = str(item.get("type") or "")
            type_label = {"tree": "目录", "blob": "文件", "commit": "子模块"}.get(
                etype, etype or "未知"
            )
            size = _format_size(item.get("size")) if etype == "blob" else "—"
            rows.append([full_path, rel, etype, type_label, size])

        def _sort_key(row: list[str]):
            parts = row[0].split("/")
            key = []
            for i, part in enumerate(parts):
                is_dir = "/".join(parts[: i + 1]) in dirs
                key.append((0 if is_dir else 1, part.lower()))
            return tuple(key)

        rows.sort(key=_sort_key)
        full_total = len(rows)
        truncated = api_truncated or skipped_deep > 0 or full_total > MAX_TREE_ROWS
        shown = rows[:MAX_TREE_ROWS]
        lines = _tree_lines(
            shown,
            prefix=prefix,
            truncated=truncated,
            skipped_deep=skipped_deep,
            api_truncated=api_truncated,
            full_total=full_total,
        )
        notes.append(
            f"文件列表来自 GitHub git/trees?recursive=1（最多 {MAX_TREE_ROWS} 行、{MAX_TREE_DEPTH} 层）"
        )
        return "\n".join(lines), notes
    except CancelledError:
        raise
    except _GitHubApiProblem as exc:
        tree_problem = exc.message
    except WebMDError as exc:
        tree_problem = str(exc)

    # 回退：contents 接口只列目标目录的直接子项
    notes.append(f"git/trees 获取失败（{tree_problem}），已回退为 contents 接口的顶层列表")
    try:
        sub_q = "/" + quote(prefix, safe="/") if prefix else ""
        q = f"?ref={quote(ref, safe='')}" if ref else ""
        data, _resp = _api_get_json(
            f"{repo_path}/contents{sub_q}{q}",
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            deadline=deadline,
            what="GitHub 目录内容",
        )
        if isinstance(data, dict):  # 指向了单个文件
            data = [data]
        if not isinstance(data, list):
            raise _GitHubApiProblem("contents 返回格式异常")
        rows = []
        for item in data:
            if not isinstance(item, dict):
                continue
            itype = str(item.get("type") or "")
            type_label = {
                "dir": "目录", "file": "文件", "symlink": "符号链接", "submodule": "子模块",
            }.get(itype, itype or "未知")
            size = _format_size(item.get("size")) if itype == "file" else "—"
            rows.append(
                [
                    str(item.get("path") or item.get("name") or ""),
                    str(item.get("name") or ""),
                    itype,
                    type_label,
                    size,
                ]
            )
        rows.sort(key=lambda row: (0 if row[3] == "目录" else 1, row[0].lower()))
        truncated = len(rows) > MAX_TREE_ROWS
        lines = _tree_lines(
            rows[:MAX_TREE_ROWS],
            prefix=prefix,
            truncated=truncated,
            skipped_deep=0,
            api_truncated=False,
            full_total=len(rows),
        )
        lines.append("> 说明：GitHub 文件树接口不可用，以上仅为目录的顶层列表。")
        notes.append("文件列表降级为 contents 顶层列表（未递归）")
        return "\n".join(lines), notes
    except CancelledError:
        raise
    except (_GitHubApiProblem, WebMDError) as exc:
        msg = exc.message if isinstance(exc, _GitHubApiProblem) else str(exc)
        notes.append(f"文件列表获取失败：{msg}")
        return f"（文件列表获取失败：{_md_cell(msg)}）", notes


def _fetch_latest_release(
    owner: str,
    repo: str,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    deadline: Optional[float] = None,
) -> tuple[str, list[str]]:
    notes: list[str] = []
    repo_path = f"/repos/{quote(owner, safe='')}/{quote(repo, safe='')}"
    try:
        data, _resp = _api_get_json(
            f"{repo_path}/releases/latest",
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            deadline=deadline,
            what="GitHub 最新 Release",
        )
    except CancelledError:
        raise
    except _GitHubApiProblem as exc:
        if exc.not_found:
            notes.append("GitHub releases/latest 返回 404（没有 Release），已跳过「最新发布」")
            return "", notes
        notes.append(f"最新 Release 获取失败：{exc.message}")
        return "", notes
    except WebMDError as exc:
        notes.append(f"最新 Release 获取失败：{exc}")
        return "", notes
    if not isinstance(data, dict):
        notes.append("最新 Release 获取失败：GitHub API 返回格式异常")
        return "", notes
    tag = str(data.get("tag_name") or "").strip() or "（未命名版本）"
    name = str(data.get("name") or "").strip()
    tag_line = tag + (f"（{name}）" if name and name != tag else "")
    lines = ["## 最新发布", ""]
    lines.append(f"- 版本：{tag_line}")
    lines.append(f"- 发布时间：{_format_github_time(data.get('published_at'))}")
    lines.append(f"- 预发布：{'是' if data.get('prerelease') else '否'}")
    html_url = str(data.get("html_url") or "").strip()
    if html_url:
        lines.append(f"- 发布链接：{html_url}")
    body = str(data.get("body") or "").strip()
    if body:
        if len(body) > MAX_RELEASE_BODY_CHARS:
            body = (
                body[:MAX_RELEASE_BODY_CHARS].rstrip()
                + "\n\n> （发布说明过长，已截断）"
            )
            notes.append(
                f"最新 Release 说明超过 {MAX_RELEASE_BODY_CHARS} 字符，已截断"
            )
        lines.extend(["", "### 发布说明", "", body])
    return "\n".join(lines), notes


def _fetch_contributor_count(
    owner: str,
    repo: str,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    deadline: Optional[float] = None,
) -> Optional[int]:
    """可选信息：贡献者数（分页 Link 的 last 页号，或单页列表长度）。失败返回 None。"""
    repo_path = f"/repos/{quote(owner, safe='')}/{quote(repo, safe='')}"
    try:
        resp = _http_get(
            _api_url(f"{repo_path}/contributors?per_page=1&anon=1"),
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            headers=_github_api_headers(),
            deadline=deadline,
            what="GitHub 贡献者",
        )
        if resp.status != 200:
            return None
        data = json.loads(resp.body.decode("utf-8"))
        if not isinstance(data, list):
            return None
        link = resp.headers.get("link", "")
        m = re.search(r'[?&]page=(\d+)>;\s*rel="last"', link)
        if m:
            return int(m.group(1))
        return len(data)
    except CancelledError:
        raise
    except Exception:  # noqa: BLE001 - 可选信息，失败静默省略
        return None


# ---------------------------------------------------------------------------
# GitHub 仓库主流程
# ---------------------------------------------------------------------------
def _github_web_fallback(
    owner: str,
    repo: str,
    canonical: str,
    out_dir,
    *,
    api_problem: str,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    timeout: float = 60,
) -> dict:
    """API 限流/不可用时的回退：抓 GitHub 网页 HTML → Markdown。

    尽量从网页内嵌 JSON 补充「仓库信息」表（Stars/Forks/Watchers/许可证/默认分支/话题）与
    顶层文件列表，并优先只转换 README 的 <article> 区域；解析失败则退化为整页 <main> 的
    HTML→Markdown，保证仍保留页面可见结构文字。
    """
    _require_network(network_allowed)
    _check_cancel(cancel_event)
    problem = _brief(api_problem, 240) or "未知错误"
    _emit(log, f"[联网] GitHub API 不可用（{problem}），回退到抓取 GitHub 网页 HTML：{canonical}")
    deadline = _deadline_from(timeout)
    try:
        html_text, final_url = _fetch_html_document(
            canonical,
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            deadline=deadline,
        )
        _check_cancel(cancel_event)
        embedded = _extract_github_embedded(html_text)
        article_html = _extract_github_readme_html(html_text)
        main_html = _extract_github_main(html_text)
        body = ""
        section_title = "## 网页内容"
        conv_notes: list[str] = []
        if article_html:
            body, conv_notes = _convert_html_to_markdown(
                article_html, log=log, cancel_event=cancel_event
            )
            if body.strip():
                section_title = "## README"
        if not body.strip():
            body, conv_notes = _convert_html_to_markdown(
                main_html, log=log, cancel_event=cancel_event
            )
            section_title = "## 网页内容"
        if not body.strip() and not embedded:
            raise WebMDError("GitHub 页面未能提取到有效文本。")
    except CancelledError:
        raise
    except WebMDError as exc:
        raise WebMDError(
            f"GitHub 仓库抓取失败：{problem}；回退抓取 GitHub 网页也失败：{exc}"
        ) from exc
    _check_cancel(cancel_event)
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    title = f"{owner}/{repo}"
    parts: list[str] = [f"# {title}"]
    description = _clean_ws(embedded.get("description") or "")
    if description:
        parts.append(f"> {description}")
    meta_lines = [
        f"> 来源：{final_url}",
        f"> 抓取时间：{stamp}",
        f"> 说明：GitHub API 不可用（{problem}），已回退为 GitHub 网页 HTML→Markdown"
        + (
            "；仓库信息与顶层文件列表解析自网页内嵌数据，可能不如 API 结果完整"
            if embedded
            else "；页面导航等可见文字可能一并保留"
        )
        + "。",
    ]
    parts.append("\n".join(meta_lines))

    has_meta = embedded.get("_has_sidebar") or embedded.get("_has_repo")
    if has_meta:
        rows: list[tuple[str, str]] = []
        if "stargazerCount" in embedded:
            rows.append(("Stars", str(embedded["stargazerCount"])))
        if "forksCount" in embedded:
            rows.append(("Forks", str(embedded["forksCount"])))
        if "watcherCount" in embedded:
            rows.append(("Watchers（订阅者）", str(embedded["watcherCount"])))
        lic = embedded.get("license")
        if isinstance(lic, dict) and (lic.get("spdx") or lic.get("name")):
            rows.append(("许可证", str(lic.get("spdx") or lic.get("name"))))
        else:
            rows.append(("许可证", "未声明（网页未识别到）"))
        if embedded.get("default_branch"):
            rows.append(("默认分支", str(embedded["default_branch"])))
        if "topics" in embedded:
            topics = embedded.get("topics") or []
            topic_text = "、".join(
                f"`{_clean_ws(t).replace('`', '')}`" for t in topics if _clean_ws(t)
            ) or "—"
            rows.append(("话题", topic_text))
        if embedded.get("archived"):
            rows.append(("已归档", "是"))
        if embedded.get("fork"):
            rows.append(("是否派生（Fork）", "是"))
        rows.append(("仓库地址", canonical))
        parts.append("## 仓库信息")
        parts.append(
            "\n".join(
                ["| 项目 | 值 |", "|---|---|"]
                + [f"| {name} | {value} |" for name, value in rows]
            )
        )

    if body.strip():
        parts.append(section_title)
        parts.append(body.strip())

    items = [it for it in (embedded.get("items") or []) if isinstance(it, dict) and it.get("path")]
    if items:
        tree_lines = ["| 名称 | 类型 | 大小 |", "|---|---|---|"]
        for item in items[:MAX_TREE_ROWS]:
            ctype = str(item.get("content_type") or "").lower()
            if ctype in ("directory", "dir", "tree"):
                label = "目录"
            elif ctype in ("file", "blob"):
                label = "文件"
            else:
                label = ctype or "未知"
            tree_lines.append(f"| {_md_cell(item['path'])} | {label} | — |")
        tree_lines.append("")
        tree_lines.append(
            "> 说明：GitHub API 不可用，以上仅列出 GitHub 网页内嵌的顶层条目（最多 "
            f"{MAX_TREE_ROWS} 项，大小未知）。"
        )
        if len(items) > MAX_TREE_ROWS:
            tree_lines.append(f"> 已截断：仅显示前 {MAX_TREE_ROWS} 项。")
        parts.append("## 文件列表")
        parts.append("\n".join(tree_lines))

    markdown = "\n\n".join(parts).rstrip() + "\n"
    stem = sanitize_filename(f"{owner}-{repo}")
    path = _write_markdown_atomic(Path(out_dir), stem, markdown)
    notes = [
        f"GitHub API 不可用（{problem}），已回退为 GitHub 网页 HTML→Markdown",
        "回退页面尽量只取 <article>/<main> 区域，去掉站点级导航与页脚",
    ]
    if embedded:
        if has_meta:
            notes.append(
                "仓库信息的 Stars/Forks/Watchers/许可证/默认分支/话题解析自 GitHub 网页内嵌 JSON（可能不完整）"
            )
        if items:
            notes.append("顶层文件列表解析自 GitHub 网页内嵌 JSON（仅顶层、无大小）")
    else:
        notes.append("未从网页内嵌数据解析到侧栏/文件列表，输出为纯网页 Markdown")
    notes.extend(conv_notes)
    _emit(log, f"[完成] 已保存 GitHub 网页回退 Markdown：{path}（{len(markdown)} 字符）")
    return {
        "path": str(path),
        "title": title,
        "kind": "github_repo",
        "url": final_url,
        "chars": len(markdown),
        "notes": notes,
    }


def github_repo_to_markdown(
    url: Any,
    out_dir,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    timeout: float = 60,
) -> dict:
    """GitHub 仓库 → 结构化 Markdown（元数据表 + README + 文件列表 + 最新发布）。"""
    _require_network(network_allowed)
    _check_cancel(cancel_event)
    raw = str(url or "").strip()
    parsed = _parse_github_url(raw)
    if parsed is None:
        raise WebMDError(
            f"不是有效的 GitHub 仓库链接：{raw[:120] or '（空）'}"
            "（示例：https://github.com/owner/repo）"
        )
    owner, repo, branch_hint, subpath = parsed
    canonical = f"{GITHUB_WEB_BASE.rstrip('/')}/{owner}/{repo}"
    if branch_hint:
        canonical += "/tree/" + _url_path(branch_hint)
        if subpath:
            canonical += "/" + _url_path(subpath)
    deadline = _deadline_from(timeout)
    notes: list[str] = []
    _emit(
        log,
        f"[联网] GitHub 仓库：{owner}/{repo}" + (f"（子目录 {subpath}）" if subpath else ""),
    )

    repo_path = f"/repos/{quote(owner, safe='')}/{quote(repo, safe='')}"
    try:
        meta, _meta_resp = _api_get_json(
            repo_path,
            network_allowed=network_allowed,
            log=log,
            cancel_event=cancel_event,
            deadline=deadline,
            what="GitHub 仓库信息",
        )
        if not isinstance(meta, dict):
            raise _GitHubApiProblem("GitHub API 返回的仓库信息格式异常")
    except CancelledError:
        raise
    except _GitHubApiProblem as exc:
        if exc.not_found:
            raise WebMDError(
                f"GitHub 仓库不存在或无权访问：{owner}/{repo}（GitHub API 返回 404）。"
                "请检查仓库名是否正确；私有仓库需要登录，本工具不读取登录状态。"
            ) from exc
        return _github_web_fallback(
            owner, repo, canonical, out_dir,
            api_problem=exc.message,
            network_allowed=network_allowed, log=log, cancel_event=cancel_event, timeout=timeout,
        )
    except WebMDError as exc:
        return _github_web_fallback(
            owner, repo, canonical, out_dir,
            api_problem=str(exc),
            network_allowed=network_allowed, log=log, cancel_event=cancel_event, timeout=timeout,
        )

    default_branch = str(meta.get("default_branch") or "").strip()
    branch = branch_hint or default_branch
    display_name = str(meta.get("full_name") or f"{owner}/{repo}")
    description = _clean_ws(meta.get("description") or "")

    contributor_count = _fetch_contributor_count(
        owner, repo,
        network_allowed=network_allowed, log=log, cancel_event=cancel_event, deadline=deadline,
    )

    readme_text, readme_notes = _fetch_readme_markdown(
        owner, repo, branch,
        network_allowed=network_allowed, log=log, cancel_event=cancel_event, deadline=deadline,
    )
    tree_body, tree_notes = _fetch_tree_markdown(
        owner, repo, branch, subpath,
        network_allowed=network_allowed, log=log, cancel_event=cancel_event, deadline=deadline,
    )
    release_section, release_notes = _fetch_latest_release(
        owner, repo,
        network_allowed=network_allowed, log=log, cancel_event=cancel_event, deadline=deadline,
    )
    notes.extend(readme_notes)
    notes.extend(tree_notes)
    notes.extend(release_notes)
    notes.insert(0, "仓库元数据来自 GitHub 官方 REST API")
    if contributor_count is None:
        notes.append("贡献者数：未获取到（可选信息，已省略）")

    watchers = meta.get("subscribers_count")
    if watchers is None:
        watchers = meta.get("watchers_count")
    topics = meta.get("topics") or []
    topic_text = "、".join(
        f"`{_clean_ws(t).replace('`', '')}`" for t in topics if _clean_ws(t)
    ) or "—"
    homepage = str(meta.get("homepage") or "").strip()

    rows: list[tuple[str, str]] = [
        ("Stars", str(meta.get("stargazers_count", "—"))),
        ("Forks", str(meta.get("forks_count", "—"))),
        ("Watchers（订阅者）", str(watchers if watchers is not None else "—")),
        ("许可证", _license_text(meta.get("license"))),
        ("主要语言", str(meta.get("language") or "—")),
        ("默认分支", default_branch or "—"),
        ("最近推送", _format_github_time(meta.get("pushed_at"))),
        ("主页", _md_cell(homepage) if homepage else "—"),
        ("话题", topic_text),
        ("开放 Issue", str(meta.get("open_issues_count", "—"))),
    ]
    if contributor_count is not None:
        rows.append(("贡献者", str(contributor_count)))
    rows.append(("仓库地址", canonical))
    if meta.get("archived"):
        rows.append(("已归档", "是"))
    if meta.get("fork"):
        rows.append(("是否派生（Fork）", "是"))

    table = "\n".join(
        ["| 项目 | 值 |", "|---|---|"] + [f"| {name} | {value} |" for name, value in rows]
    )
    parts = [
        f"# {display_name}",
        f"> {description}" if description else "> （仓库未填写描述）",
        "## 仓库信息",
        table,
        "## README",
        readme_text.strip() or "（README 为空）",
        "## 文件列表",
        tree_body.strip(),
    ]
    if release_section.strip():
        parts.append(release_section.strip())
    markdown = "\n\n".join(parts).rstrip() + "\n"

    stem = sanitize_filename(f"{owner}-{repo}")
    path = _write_markdown_atomic(Path(out_dir), stem, markdown)
    _emit(log, f"[完成] 已保存 GitHub 仓库 Markdown：{path}（{len(markdown)} 字符）")
    return {
        "path": str(path),
        "title": display_name,
        "kind": "github_repo",
        "url": canonical,
        "chars": len(markdown),
        "notes": notes,
    }


# ---------------------------------------------------------------------------
# 统一入口
# ---------------------------------------------------------------------------
def fetch_url_to_markdown(
    url: Any,
    out_dir,
    *,
    network_allowed: bool = False,
    log: Optional[Callable[[str], None]] = None,
    cancel_event=None,
    timeout: float = 60,
) -> dict:
    """统一入口：GitHub 仓库页走官方 API，其它 http/https 网页走 HTML→Markdown。"""
    _require_network(network_allowed)
    _check_cancel(cancel_event)
    text = _strip_angle_brackets(str(url or "").strip())
    if not text:
        raise WebMDError(
            "链接为空：请填写 http:// 或 https:// 开头的网页链接，或 https://github.com/owner/repo"
        )
    normalized = _normalize_input_url(text)
    if _parse_github_url(normalized) is not None:
        return github_repo_to_markdown(
            normalized, out_dir,
            network_allowed=network_allowed, log=log,
            cancel_event=cancel_event, timeout=timeout,
        )
    return _web_page_to_markdown(
        normalized, out_dir,
        network_allowed=network_allowed, log=log,
        cancel_event=cancel_event, timeout=timeout,
    )
