"""引擎包：用 pkgutil 自动导入本目录下所有模块，触发 @register。

新增转换引擎只需在本目录放一个 .py 文件，无需改这里或界面。
"""
import importlib
import pkgutil

# 已发现的模块名（调试用）
FOUND: list = []

for _mod in pkgutil.iter_modules(__path__):
    if _mod.name.startswith("_") or _mod.name == "base":
        continue
    try:
        importlib.import_module(f"{__name__}.{_mod.name}")
        FOUND.append(_mod.name)
    except Exception as _exc:  # 单个引擎导入失败不影响其它引擎
        FOUND.append(f"{_mod.name} (导入失败: {_exc})")
