"""引擎注册表：自动发现 engines/ 下所有适配器，按 (源扩展名, 目标格式) 生成引擎链。

UI 的目标格式由本模块生成，不在界面里硬编码格式清单。
"""
from __future__ import annotations

import threading
from typing import Optional

_lock = threading.RLock()
_discovered = False
_instances: list = []
_avail_cache: dict = {}


def discover(force: bool = False):
    """导入 engines 包（触发 pkgutil 自动发现），并实例化已注册的适配器。"""
    global _discovered, _instances
    with _lock:
        if _discovered and not force:
            return _instances
        import engines  # noqa: F401  导入即执行自动发现
        from engines.base import registered_classes

        classes = registered_classes()
        # 新建实例，保证每次 refresh 后配置改动生效
        _instances = []
        for cls in classes:
            try:
                _instances.append(cls())
            except Exception:
                continue
        _avail_cache.clear()
        _discovered = True
        return _instances


def invalidate() -> None:
    with _lock:
        _avail_cache.clear()


def all_engines() -> list:
    return dispose_cache_safe(discover())


def dispose_cache_safe(items):
    return list(items)


def availability(engine, refresh: bool = False) -> tuple[bool, str, str]:
    key = engine.id
    with _lock:
        if not refresh and key in _avail_cache:
            return _avail_cache[key]
    try:
        ok, reason, version = engine.available()
        result = (bool(ok), str(reason or ""), str(version or ""))
    except Exception as exc:  # 适配器 available() 自己出错不能拖垮 UI
        result = (False, f"可用性检查异常：{exc}", "")
    with _lock:
        _avail_cache[key] = result
    return result


def engines_for(src_ext: str, dst_ext: str, refresh: bool = False) -> list:
    """按优先级返回支持该转换且当前可用的引擎实例列表。"""
    src_ext = (src_ext or "").lower().lstrip(".")
    dst_ext = (dst_ext or "").lower().lstrip(".")
    out = []
    for eng in all_engines():
        try:
            if not eng.supports(src_ext, dst_ext):
                continue
        except Exception:
            continue
        ok, _reason, _ver = availability(eng, refresh=refresh)
        if ok:
            out.append(eng)
    out.sort(key=lambda e: (getattr(e, "priority", 100), getattr(e, "id", "")))
    return out


def targets(src_ext: str, refresh: bool = False) -> list:
    """单个源扩展名当前可用的全部目标扩展名（用于下拉）。"""
    src_ext = (src_ext or "").lower().lstrip(".")
    result = set()
    for eng in all_engines():
        ok, _r, _v = availability(eng, refresh=refresh)
        if not ok:
            continue
        for dst in eng.capabilities.get(src_ext, set()) or set():
            if dst == src_ext:
                continue          # 同格式转换 = 合并/打包类操作，由场景按钮或合并开关触发，不放进普通下拉
            result.add(dst)
        extra = getattr(eng, "extra_targets", None)
        if callable(extra):
            try:
                for dst in extra(src_ext) or []:
                    if dst != src_ext:
                        result.add(dst)
            except Exception:
                pass
    return sorted(result)


def common_targets(src_exts, refresh: bool = False) -> list:
    """队列中所有文件共同可用的目标（交集）。混合类型无交集时返回空。"""
    exts = [e.lower().lstrip(".") for e in src_exts if e]
    if not exts:
        return []
    sets = [set(targets(e, refresh=refresh)) for e in set(exts)]
    if not sets:
        return []
    inter = set.intersection(*sets)
    return sorted(inter)


def capabilities_matrix() -> dict:
    """{src_ext: sorted([dst, ...])}，不检查可用性（供文档/调试）。"""
    matrix: dict = {}
    for eng in all_engines():
        for src, dsts in (eng.capabilities or {}).items():
            matrix.setdefault(src, set())
            matrix[src].update(dsts)
    return {k: sorted(v) for k, v in sorted(matrix.items())}


def engines_info(refresh: bool = False) -> list:
    """状态页用：[{id, name, priority, available, reason, version, caps_count}]。"""
    rows = []
    for eng in all_engines():
        ok, reason, version = availability(eng, refresh=refresh)
        rows.append({
            "id": eng.id,
            "name": eng.name,
            "priority": getattr(eng, "priority", 100),
            "available": ok,
            "reason": reason,
            "version": version,
            "caps_count": sum(len(v) for v in (eng.capabilities or {}).values()),
        })
    rows.sort(key=lambda r: (r["priority"], r["id"]))
    return rows
