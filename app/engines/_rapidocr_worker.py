# -*- coding: utf-8 -*-
"""RapidOCR 子进程 worker（仅供 engines/rapidocr_engine.py 调用；不联网）。

用法：
    python _rapidocr_worker.py --check
        只 import rapidocr_onnxruntime 并打印 ``OK|<包版本>|<Python版本>``，
        供引擎 available() 快速探活，不初始化模型。
    python _rapidocr_worker.py <image_path> <result_txt_path>
        初始化 RapidOCR 并识别一张图片（支持中文路径），把按返回顺序的文本行
        以 UTF-8（换行 \\n）写入 result_txt_path；失败时向 stderr 输出中文原因
        并以非 0 退出。

RapidOCR 的 ``engine(image)`` 返回 ``(result, elapse)``：有文字时 result 为
``[[四点框, 文本, 置信度], ...]``，无文字时为 None。本 worker 保留所有非空文本
（不按置信度过滤），不访问网络、不下载模型，所用模型随 rapidocr_onnxruntime
包安装在 OCR 虚拟环境中。
"""
from __future__ import annotations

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
    """快速探活：只 import，不创建 RapidOCR 实例、不加载模型。"""
    import importlib.metadata as metadata

    import rapidocr_onnxruntime as module

    try:
        version = metadata.version("rapidocr_onnxruntime")
    except Exception:  # noqa: BLE001
        version = getattr(module, "__version__", "") or "unknown"
    print("OK|" + str(version) + "|" + sys.version.split()[0])
    return 0


def _ocr(image_path: str, result_path: str) -> int:
    if not os.path.isfile(image_path):
        sys.stderr.write("待识别的图片文件不存在：" + image_path + "\n")
        return 2
    from rapidocr_onnxruntime import RapidOCR

    engine = RapidOCR()
    result, _elapse = engine(image_path)

    lines = []
    if result:
        for item in result:
            try:
                text = item[1]
            except (IndexError, TypeError):
                continue
            if text is None:
                continue
            text = str(text).strip()
            if text:
                lines.append(text)

    tmp_path = result_path + ".part"
    try:
        with open(tmp_path, "w", encoding="utf-8", newline="\n") as fh:
            fh.write("\n".join(lines))
        os.replace(tmp_path, result_path)
    except Exception:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise
    return 0


def main(argv) -> int:
    args = list(argv[1:])
    if args == ["--check"]:
        return _check()
    if len(args) != 2:
        sys.stderr.write("用法：_rapidocr_worker.py --check | <image_path> <result_txt_path>\n")
        return 2
    image_path, result_path = args
    return _ocr(image_path, result_path)


if __name__ == "__main__":
    _force_utf8_stdio()
    try:
        code = main(sys.argv)
    except Exception as exc:  # noqa: BLE001
        sys.stderr.write("RapidOCR worker 失败：%s: %s\n" % (type(exc).__name__, exc))
        traceback.print_exc()
        code = 1
    sys.exit(code)
