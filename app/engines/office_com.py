"""MS Office（COM）适配器：使用本机桌面版 Office 将常见文档导出为 PDF。"""
from __future__ import annotations

import atexit
import gc
import importlib
import shutil
import sys
import tempfile
import threading
from pathlib import Path

from engines.base import (
    EngineAdapter,
    register,
    ConversionError,
    CancelledError,
    resolve_exe,
    probe_version,
)

try:
    import winreg
except ImportError:  # 非 Windows 环境仅用于给出不可用原因
    winreg = None


_WORD_EXTS = {"doc", "docx", "docm", "dotx", "rtf", "txt", "html", "htm"}
_EXCEL_EXTS = {"xls", "xlsx", "xlsm", "csv", "tsv"}
_PPT_EXTS = {"ppt", "pptx", "pps", "ppsx"}
_HOST_BY_EXT = {
    **{ext: "word" for ext in _WORD_EXTS},
    **{ext: "excel" for ext in _EXCEL_EXTS},
    **{ext: "ppt" for ext in _PPT_EXTS},
}
_HOST_LABELS = {"word": "Word", "excel": "Excel", "ppt": "PowerPoint"}
_PROGIDS = (
    ("Word", "Word.Application"),
    ("Excel", "Excel.Application"),
    ("PowerPoint", "PowerPoint.Application"),
)

# 同一进程内也保证 COM 任务串行；runner 本身也是串行队列。
_COM_LOCK = threading.Lock()


def _clip(text: str, limit: int) -> str:
    value = str(text or "").strip()
    if len(value) <= limit:
        return value
    return value[: max(0, limit - 1)].rstrip() + "…"


def _nonempty_file(path: Path) -> bool:
    try:
        return path.is_file() and path.stat().st_size > 0
    except OSError:
        return False


_OFFICE_NAMES = {"WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE"}


def _office_pids() -> set:
    """当前已存在的 Office 进程 PID（超时清理时只动本次新启动的，不误杀用户窗口）。"""
    try:
        import psutil
        return {
            p.pid
            for p in psutil.process_iter(["name"])
            if (p.info.get("name") or "").upper() in _OFFICE_NAMES
        }
    except Exception:
        return set()


def _kill_new_office(before: set) -> None:
    try:
        import psutil
        for p in psutil.process_iter(["name"]):
            try:
                if (p.info.get("name") or "").upper() in _OFFICE_NAMES and p.pid not in before:
                    p.kill()
            except Exception:
                pass
    except Exception:
        pass


def _unlink_quietly(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


def _import_com_modules():
    """导入 COM 客户端；TEMP 下的全局 gen_py 不可写时改用本进程私有缓存。"""
    import pythoncom
    import win32com

    try:
        import win32com.client as client

        return pythoncom, client
    except Exception:
        # 少数受限环境里 %TEMP%\\gen_py 的 ACL 不允许访问；DispatchEx 本身
        # 不需要提前生成 makepy 模块，把缓存定向到可写的私有临时目录即可。
        cache_dir = Path(tempfile.mkdtemp(prefix="B2Plus_win32com_"))
        atexit.register(shutil.rmtree, str(cache_dir), True)
        win32com.__gen_path__ = str(cache_dir)
        gen_py = sys.modules.get("win32com.gen_py")
        if gen_py is not None:
            gen_py.__path__ = [str(cache_dir)]
        importlib.invalidate_caches()
        client = importlib.import_module("win32com.client")
        return pythoncom, client


def _registry_default(subkey: str):
    """读取 HKCR 子键的默认值；键不存在或读取失败时返回 None。"""
    if winreg is None:
        return None
    key = None
    try:
        key = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, subkey)
        value, _kind = winreg.QueryValueEx(key, "")
        return value
    except OSError:
        return None
    finally:
        if key is not None:
            try:
                winreg.CloseKey(key)
            except OSError:
                pass


def _registry_key_exists(subkey: str) -> bool:
    if winreg is None:
        return False
    key = None
    try:
        key = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, subkey)
        return True
    except OSError:
        return False
    finally:
        if key is not None:
            try:
                winreg.CloseKey(key)
            except OSError:
                pass


def _progid_registered(progid: str) -> bool:
    """只查注册表，不启动 Office，避免探活时弹窗或拖慢启动。"""
    clsid = _registry_default(f"{progid}\\CLSID")
    if not isinstance(clsid, str) or not clsid.strip():
        return False
    return _registry_key_exists(f"CLSID\\{clsid.strip()}")


def _set_optional(obj, name: str, value) -> None:
    """设置可选 COM 属性；个别 Office 版本不支持该属性时不让整体失败。"""
    try:
        setattr(obj, name, value)
    except Exception:
        pass


def _com_error_detail(exc: BaseException) -> str:
    """从 pywintypes.com_error 或普通异常中提取可读的短诊断。"""
    parts: list[str] = []
    args = getattr(exc, "args", ()) or ()

    hresult = getattr(exc, "hresult", None)
    if not isinstance(hresult, int) and args and isinstance(args[0], int):
        hresult = args[0]
    if isinstance(hresult, int) and hresult != 0:
        parts.append(f"HRESULT 0x{hresult & 0xFFFFFFFF:08X}")

    excepinfo = getattr(exc, "excepinfo", None)
    if isinstance(excepinfo, (tuple, list)):
        for index in (1, 2):
            if index < len(excepinfo) and excepinfo[index]:
                value = str(excepinfo[index]).strip()
                if value and value not in parts:
                    parts.append(value)

    for arg in args:
        if isinstance(arg, str):
            value = arg.strip()
            if value and value not in parts:
                parts.append(value)

    if not parts:
        value = str(exc).strip()
        parts.append(value or exc.__class__.__name__)
    return "；".join(parts)


@register
class OfficeComEngine(EngineAdapter):
    id = "office_com"
    name = "MS Office (COM)"
    priority = 10
    capabilities = {
        ext: {"pdf"}
        for ext in (_WORD_EXTS | _EXCEL_EXTS | _PPT_EXTS)
    }

    def available(self) -> tuple[bool, str, str]:
        if sys.platform != "win32":
            return False, "MS Office COM 仅支持 Windows。", ""
        try:
            # 延迟到可用性检查时才导入；只导入 pywin32，不启动任何 Office 宿主。
            _import_com_modules()
        except Exception as exc:
            return (
                False,
                "pywin32（win32com/pythoncom）不可用："
                f"{_clip(str(exc), 160)}。请在项目虚拟环境安装 pywin32。",
                "",
            )

        try:
            hosts = [
                label
                for label, progid in _PROGIDS
                if _progid_registered(progid)
            ]
        except Exception as exc:
            return False, f"检查 Office COM 注册失败：{_clip(str(exc), 160)}", ""
        if not hosts:
            return (
                False,
                "未检测到 Microsoft Word、Excel 或 PowerPoint 的 COM 注册。"
                "请确认已安装桌面版 Office，或改用 LibreOffice。",
                "",
            )
        return True, "", "/".join(hosts) + " COM 已注册"

    def convert(self, job, ctx) -> list[Path]:
        """在独立线程中跑 COM；超过 com_timeout_seconds（默认 90 秒）判失败并清理本次启动的 Office。"""
        timeout = float(ctx.config.get("com_timeout_seconds", 90) or 90)
        box: dict = {}
        before = _office_pids()

        def _worker():
            try:
                box["out"] = self._convert_impl(job, ctx)
            except BaseException as exc:  # 把异常原样带回调用线程
                box["err"] = exc

        th = threading.Thread(target=_worker, name="fmtconv-com", daemon=True)
        th.start()
        th.join(timeout)
        if th.is_alive():
            _kill_new_office(before)
            raise ConversionError(
                f"MS Office COM 处理超时（超过 {int(timeout)} 秒）。"
                "可能是 Office 正在等待激活/登录/安全确认弹窗；已终止本次启动的 Office 进程，"
                "将自动改用 LibreOffice 重试。"
            )
        if "err" in box:
            raise box["err"]
        return box.get("out", [])

    def _convert_impl(self, job, ctx) -> list[Path]:
        ctx.check_cancel()
        src = Path(job.src)
        ext = (getattr(job, "ext", "") or src.suffix.lstrip(".")).lower()
        target = str(job.target or "").lower().lstrip(".")
        if ext not in self.capabilities:
            raise ConversionError(f"MS Office COM 不支持源格式 .{ext or '?'}。")
        if target != "pdf":
            raise ConversionError(
                "MS Office COM 适配器仅支持转换为 PDF；其它格式请使用 LibreOffice。"
            )
        if not src.is_file():
            raise ConversionError(f"源文件不存在或不是文件：{src}")

        try:
            pythoncom, win32com_client = _import_com_modules()
        except Exception as exc:
            detail = _clip(str(exc), 180)
            raise ConversionError(
                _clip(
                    "pywin32（win32com/pythoncom）不可用，无法使用 MS Office COM："
                    f"{detail}。请在项目虚拟环境安装 pywin32，或改用 LibreOffice。",
                    600,
                )
            ) from exc

        kind = _HOST_BY_EXT[ext]
        label = _HOST_LABELS[kind]
        out = ctx.temp_out("pdf")
        _unlink_quietly(out)

        app = None
        active = None
        com_initialized = False
        succeeded = False
        try:
            if True:  # runner 串行执行；不使用全局锁，避免超时线程长期占锁阻塞后续任务
                ctx.check_cancel()
                try:
                    pythoncom.CoInitialize()
                    com_initialized = True
                    ctx.progress(0.1)

                    if kind == "word":
                        app = win32com_client.DispatchEx("Word.Application")
                        _set_optional(app, "Visible", False)
                        _set_optional(app, "DisplayAlerts", 0)
                        try:
                            active = app.Documents.Open(
                                str(src),
                                ReadOnly=True,
                                AddToRecentFiles=False,
                                Visible=False,
                            )
                        except Exception:
                            # 老版本 Word 可能不接受部分可选命名参数，退回只读打开。
                            active = app.Documents.Open(str(src), ReadOnly=True)
                        ctx.check_cancel()
                        active.ExportAsFixedFormat(
                            OutputFileName=str(out), ExportFormat=17
                        )
                    elif kind == "excel":
                        app = win32com_client.DispatchEx("Excel.Application")
                        _set_optional(app, "Visible", False)
                        _set_optional(app, "DisplayAlerts", False)
                        active = app.Workbooks.Open(str(src), ReadOnly=True)
                        ctx.check_cancel()
                        active.ExportAsFixedFormat(0, str(out))
                    else:
                        app = win32com_client.DispatchEx("PowerPoint.Application")
                        active = app.Presentations.Open(
                            str(src), ReadOnly=True, Untitled=False, WithWindow=False
                        )
                        ctx.check_cancel()
                        active.SaveAs(str(out), 32)

                    ctx.progress(0.9)
                    ctx.check_cancel()
                    if not _nonempty_file(out):
                        raise ConversionError(
                            f"MS Office（{label}）未生成有效的 PDF 文件。"
                            "请确认 Office 没有等待激活或安全确认，并检查源文件是否损坏。"
                        )
                    succeeded = True
                    ctx.progress(1.0)
                    return [out]
                finally:
                    # 无论成功、失败还是取消，都在释放 COM 引用前关闭文档并退出本次启动的实例。
                    if active is not None:
                        try:
                            if kind == "ppt":
                                active.Close()
                            else:
                                active.Close(False)
                        except Exception:
                            pass
                    active = None
                    if app is not None:
                        try:
                            app.Quit()
                        except Exception:
                            pass
                    app = None
                    gc.collect()
                    if com_initialized:
                        try:
                            pythoncom.CoUninitialize()
                        except Exception:
                            pass
        except CancelledError:
            raise
        except ConversionError as exc:
            raise ConversionError(_clip(str(exc), 600)) from exc
        except Exception as exc:
            detail = _com_error_detail(exc)
            message = (
                f"MS Office（{label}）转换失败：{detail}。"
                "请确认源文件未损坏、未加密，且 Office 没有被安全确认或激活弹窗阻塞；"
                "可改用 LibreOffice 重试。"
            )
            raise ConversionError(_clip(message, 600)) from exc
        finally:
            if not succeeded:
                _unlink_quietly(out)
