# -*- coding: utf-8 -*-
"""Docling 版面解析子进程 worker（仅供 engines/docling_engine.py 调用）。

用法：
    python _docling_worker.py --check
        只 import docling 并打印 ``OK|<docling 版本>|<Python 版本>``（UTF-8），
        不加载版面模型，供引擎 available() 快速探活。
    python _docling_worker.py <input_path> <output_md_path>
        打 torch.load 兼容补丁后，用 Docling 的 DocumentConverter 解析图片 / PDF，
        导出 Markdown 并以 UTF-8 原子写入 output_md_path；失败时向 stderr 输出
        中文原因并以非 0 退出。

兼容补丁（必须，Docling 2.159.2 实测）：
    rapidocr 用 ``torch.load(..., weights_only=True)`` 加载旧格式官方模型会失败。
    因此在 import docling 之前把 ``torch.load`` 包一层、强制 ``weights_only=False``。
    只用于加载本机官方 docling / rapidocr 模型；不修改 venv 里已安装的任何包。

模型与联网：
    只使用本机已缓存的 Docling 模型（用户 HuggingFace 缓存；首次运行约 10–15 秒，
    之后约 8–12 秒/页 CPU）。本 worker 不强制设置 HF_HUB_OFFLINE：模型齐全时不联网；
    若缓存不全，Docling 可能尝试联网下载缺失模型。
"""
from __future__ import annotations

import contextlib
import io
import logging
import os
import sys
import traceback


def _force_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa: BLE001
            pass


def _check() -> int:
    """快速探活：只 import docling 并读版本，不创建 DocumentConverter、不加载模型。"""
    import importlib.metadata as metadata

    import docling  # noqa: F401  只验证包可导入

    try:
        version = metadata.version("docling")
    except Exception:  # noqa: BLE001
        version = getattr(docling, "__version__", "") or "unknown"
    print("OK|" + str(version) + "|" + sys.version.split()[0])
    return 0


def _patch_torch_load() -> None:
    """必须在 import docling 之前调用：放宽 torch.load 的 weights_only。"""
    import torch

    orig = torch.load
    if getattr(orig, "_docling_loose_patch", False):
        return

    def _loose(*a, **kw):
        kw["weights_only"] = False  # 只加载官方 docling / rapidocr 本地模型
        return orig(*a, **kw)

    _loose._docling_loose_patch = True
    torch.load = _loose


def _brief(value, limit: int = 600) -> str:
    text = " ".join(str(value or "").split())
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path) -> None:
    try:
        os.unlink(path)
    except OSError:
        pass


def _convert(input_path: str, output_path: str) -> int:
    if not os.path.isfile(input_path):
        sys.stderr.write("待解析的输入文件不存在：" + input_path + "\n")
        return 2
    if not str(output_path or "").strip():
        sys.stderr.write("未指定 Markdown 输出路径\n")
        return 2

    noise = io.StringIO()
    try:
        with contextlib.redirect_stdout(noise), contextlib.redirect_stderr(noise):
            logging.disable(logging.CRITICAL)  # 抑制 docling / 模型加载的日志与进度噪声
            _patch_torch_load()
            from docling.document_converter import DocumentConverter

            result = DocumentConverter().convert(input_path)
            markdown = result.document.export_to_markdown()
    except Exception as exc:  # noqa: BLE001
        detail = _brief(exc, 600) or exc.__class__.__name__
        extra = _brief(noise.getvalue(), 800)
        sys.stderr.write(
            "无法导入 docling 或解析失败：%s: %s。请确认该 Python 环境已安装 docling、"
            "所需模型已缓存，且输入文件未损坏或加密。\n" % (type(exc).__name__, detail)
        )
        if extra:
            sys.stderr.write("Docling 过程输出（末尾）：" + extra + "\n")
        traceback.print_exc()
        return 1

    if not isinstance(markdown, str):
        markdown = "" if markdown is None else str(markdown)
    if not markdown.strip():
        sys.stderr.write(
            "Docling 未从该文件解析出内容（可能是空白页、纯空白图片或模型无法识别的版式）\n"
        )
        return 3
    if not markdown.endswith("\n"):
        markdown += "\n"

    tmp_path = output_path + ".part"
    try:
        parent = os.path.dirname(os.path.abspath(output_path))
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(tmp_path, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(markdown)
        os.replace(tmp_path, output_path)
    except Exception as exc:  # noqa: BLE001
        _unlink(tmp_path)
        sys.stderr.write("写入 Markdown 输出失败（%s）：%s\n" % (output_path, exc))
        return 1
    return 0


def main(argv) -> int:
    args = list(argv[1:])
    if args == ["--check"]:
        return _check()
    if len(args) != 2:
        sys.stderr.write("用法：_docling_worker.py --check | <input_path> <output_md_path>\n")
        return 2
    input_path, output_path = args
    return _convert(input_path, output_path)


if __name__ == "__main__":
    _force_utf8_stdio()
    try:
        code = main(sys.argv)
    except Exception as exc:  # noqa: BLE001
        sys.stderr.write("Docling worker 失败：%s: %s\n" % (type(exc).__name__, exc))
        traceback.print_exc()
        code = 1
    sys.exit(code)
