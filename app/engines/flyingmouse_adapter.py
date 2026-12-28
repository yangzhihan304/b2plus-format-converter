"""飞鼠格式适配器位（v1 预留，不安装、不启用、不注册进引擎链）。

用户以后自行安装飞鼠格式并在设置中启用前，本适配器不会出现在引擎链或自检页。
接入时读取其官方 README 记载的 `--cli capabilities --json` / `--cli targets <file> --json`
/ `--cli convert <输入...> --to <fmt> --output ... --json` 接口（2026-12-28 调研记录，未实测；
使用前请核对当时版本的接口与许可：飞鼠为非商用个人许可，需保留署名）。
"""
from __future__ import annotations

from pathlib import Path

from engines.base import EngineAdapter, resolve_exe

# 常见安装位置（仅用于将来的可用性探测；本机当前未安装飞鼠）
_DEFAULT_PATHS = [
    r"C:\Program Files\FlyingMouse Format\FlyingMouse Format.exe",
    r"C:\Program Files (x86)\FlyingMouse Format\FlyingMouse Format.exe",
]


class FlyingMouseAdapter(EngineAdapter):
    id = "flyingmouse"
    name = "飞鼠格式（未启用）"
    priority = 90
    capabilities: dict = {}   # 默认不声明任何能力 → 不会进入 Engine 链

    def available(self) -> tuple[bool, str, str]:
        exe = resolve_exe("flyingmouse", ["FlyingMouse", "flyingmouse"], _DEFAULT_PATHS)
        if not exe:
            return False, "未安装飞鼠格式（v1 不安装、不启用；仅预留适配器位）", ""
        return False, "检测到飞鼠可执行文件，但 v1 默认关闭该适配器；启用前请先实现并核对 CLI 接口", ""

    def convert(self, job, ctx):
        raise RuntimeError("飞鼠格式适配器在 v1 未启用")


# 注意：故意不加 @register —— 默认不进入注册表/引擎链。
# 将来启用时：用 @register 装饰并实现 capabilities 与 convert，再在设置里显式开启。
