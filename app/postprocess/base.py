"""后处理接口预留（v1 无任何实现、不联网、不调用 AI）。

以后新增 AI 后处理：在本目录新建模块 → 继承 PostProcessor → @register。
任何联网前必须由用户显式开启并记录日志。
"""
from __future__ import annotations

REGISTRY: list = []


class PostProcessor:
    id: str = ""
    name: str = ""
    requires_network: bool = False

    def available(self) -> tuple[bool, str]:
        return False, "v1 未启用"

    def is_enabled(self, config: dict) -> bool:
        return False

    def run(self, outputs, options: dict | None = None):
        return outputs


def register(cls):
    if cls not in REGISTRY:
        REGISTRY.append(cls)
    return cls


def enabled_processors(config: dict) -> list:
    """v1 恒返回空列表（postprocess 目录下没有已注册实现）。"""
    out = []
    for cls in REGISTRY:
        try:
            inst = cls()
            ok, _reason = inst.available()
            if ok and inst.is_enabled(config or {}) and not getattr(inst, "requires_network", True):
                out.append(inst)
        except Exception:
            continue
    return out
