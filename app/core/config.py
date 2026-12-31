"""配置读写：<项目根>/config.json（UTF-8，原子写入，不含任何密钥）。"""
from __future__ import annotations

import json
import os
import threading
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent.parent
CONFIG_PATH = ROOT / "config.json"

DEFAULTS = {
    "output_mode": "source",           # source=原文件夹 / folder=指定目录 / last=上次目录
    "last_output_dir": "",
    "engine_paths": {},                # 例：{"ffmpeg": "D:\\ffmpeg\\bin\\ffmpeg.exe"}
    "network_allowed": False,
    "ai_enabled": False,
    "window_geometry": "",
    "timeout_seconds": 1800,
    "pdf_dpi": 150,
    "jpeg_quality": 85,
    "pdf24_path": "",
    "umi_ocr_path": "",
    # ---- v1.1 ----
    "obsidian_enabled": False,        # Markdown 完成后额外复制一份到 Obsidian 库（本地复制，不联网）
    "obsidian_vault_dir": "",         # Obsidian 库根目录
    "obsidian_subdir": "格式转换",     # 库内子目录
    # ---- v1.3 本地 AI 整理（可选覆盖；留空用默认，不是必填配置） ----
    "ollama_url": "",                 # 留空 → http://127.0.0.1:11434（仅本机）
    "ollama_model": "",               # 留空 → qwen3-vl:4b-instruct
}

_lock = threading.RLock()
_cache: dict | None = None


def load() -> dict:
    global _cache
    with _lock:
        if _cache is not None:
            return dict(_cache)
        data = dict(DEFAULTS)
        try:
            raw = json.loads(CONFIG_PATH.read_text(encoding="utf-8-sig"))
            if isinstance(raw, dict):
                for k, v in raw.items():
                    if k in ("engine_paths",) and isinstance(v, dict):
                        data[k] = v
                    elif k in DEFAULTS:
                        data[k] = v
                    else:
                        data[k] = v
        except FileNotFoundError:
            pass
        except Exception:
            # 配置损坏时用默认值，不覆盖原文件
            pass
        _cache = data
        return dict(data)


def save(data: dict) -> None:
    global _cache
    with _lock:
        merged = dict(DEFAULTS)
        merged.update({k: v for k, v in (data or {}).items()})
        merged["network_allowed"] = False if not merged.get("network_allowed") else bool(merged.get("network_allowed"))
        text = json.dumps(merged, ensure_ascii=False, indent=2)
        tmp = CONFIG_PATH.with_name(CONFIG_PATH.name + "." + uuid.uuid4().hex[:8] + ".tmp")
        tmp.write_text(text, encoding="utf-8")
        os.replace(tmp, CONFIG_PATH)
        _cache = merged


def update(**kwargs) -> dict:
    data = load()
    data.update(kwargs)
    save(data)
    return data


def reload() -> dict:
    global _cache
    with _lock:
        _cache = None
    return load()
