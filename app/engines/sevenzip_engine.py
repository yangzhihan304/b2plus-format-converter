"""7-Zip 适配器：解压常见压缩包；把任意文件（单个或多个）打包成 zip。

能力：
- extract：zip/7z/tar/gz/tgz/bz2/tbz2/xz/txz/rar → 解压到 scratch 下的同名子目录；
  对 .tar.gz / .tgz / .tar.bz2 / .tbz2 / .tar.xz / .txz，若 7z 只解开外层得到一个 .tar，
  会再解一层到同一目录并删除中间的 .tar。
- zip：任意源扩展名都可打包（supports 对 dst == "zip" 恒为 True；不放进普通下拉，由“打包 ZIP”场景/合并开关触发）。
  job.extras 非空时把它们一起打包（合并开关触发）；zip 文件名与包内路径由 7z 决定：
  优先以共同父目录为 cwd、用相对路径入包；跨盘符等无法取共同父目录时先复制到 scratch 暂存目录再打包。

所有外部命令都经 ctx.run 以参数列表执行，绝不 shell。解压输出目录是 scratch 下的新目录，
绝不覆盖已有文件；最终搬运/重名加 (1) 由 runner 负责。
"""
from __future__ import annotations

import os
import shutil
from pathlib import Path

from engines.base import (
    EngineAdapter,
    register,
    ConversionError,
    CancelledError,
    resolve_exe,
    probe_version,
    app_root,
)

_ARCHIVE_EXTS = ("zip", "7z", "tar", "gz", "tgz", "bz2", "tbz2", "xz", "txz", "rar")
# 这些扩展名解开后可能只剩一个内层 .tar，需要再解一层
_DOUBLE_EXTS = {"gz", "tgz", "bz2", "tbz2", "xz", "txz"}
_EXE_NAMES = ["7z", "7z.exe"]
_DEFAULT_PATHS = [r"E:\7-Zip\7z.exe"]


def _short(exc, limit: int = 300) -> str:
    text = str(exc).replace("\r", " ").replace("\n", " ").strip()
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path) -> None:
    try:
        Path(path).unlink()
    except OSError:
        pass


def _find_7z():
    return resolve_exe("sevenzip", _EXE_NAMES, _DEFAULT_PATHS)


@register
class SevenZipEngine(EngineAdapter):
    id = "sevenzip"
    name = "7-Zip"
    priority = 10
    capabilities = {ext: {"extract"} for ext in _ARCHIVE_EXTS}

    # ---------- 能力声明 ----------
    def supports(self, src_ext: str, dst_ext: str) -> bool:
        src_ext = (src_ext or "").lower().lstrip(".")
        dst_ext = (dst_ext or "").lower().lstrip(".")
        if dst_ext == "zip":
            return True  # 任意文件都可打包为 zip（同格式目标不进下拉，由合并开关/场景触发）
        return dst_ext in self.capabilities.get(src_ext, set())

    # ---------- 可用性 ----------
    def available(self):
        exe = _find_7z()
        if not exe:
            return (
                False,
                "未找到 7z.exe。请安装 7-Zip（默认路径 E:\\7-Zip\\7z.exe 或加入 PATH），"
                "或在“设置→引擎路径”中把 sevenzip 指向 7z.exe 后重启程序。",
                "",
            )
        ver = probe_version(exe, ["i"])
        if not ver:
            return (
                False,
                f"无法运行 7z i（{exe}）。请确认该文件是可正常执行的 7-Zip，或在“设置→引擎路径”中重新指定。",
                "",
            )
        return True, "", ver

    # ---------- 入口 ----------
    def convert(self, job, ctx):
        ctx.check_cancel()
        exe = _find_7z()
        if not exe:
            raise ConversionError(
                "未找到 7z.exe。请安装 7-Zip（默认路径 E:\\7-Zip\\7z.exe 或加入 PATH），"
                "或在“设置→引擎路径”中把 sevenzip 指向 7z.exe 后重启程序。"
            )
        target = (job.target or "").strip().lower().lstrip(".")
        if target == "extract":
            return self._extract(job, ctx, exe)
        if target == "zip":
            return self._make_zip(job, ctx, exe)
        raise ConversionError(f"7-Zip 引擎不支持的目标格式：{target or '(未指定)'}")

    # ---------- 解压 ----------
    def _extract(self, job, ctx, exe):
        src = Path(job.src)
        if not src.exists() or not src.is_file():
            raise ConversionError(f"压缩包不存在：{src}")
        src_ext = (job.ext or src.suffix.lstrip(".")).lower()
        outdir = self._unique_outdir(ctx, job.stem or "extracted")

        ctx.progress(0.05)
        ctx.check_cancel()
        ctx.log(f"解压：{src.name} → {outdir.name}/")
        cmd = [exe, "x", "-y", "-bsp0", "-bso0", f"-o{outdir}", str(src)]
        ctx.run(cmd)  # 失败时 run_command 抛 ConversionError（含 stderr 摘要）
        ctx.check_cancel()
        ctx.progress(0.6)

        # 对 .tar.gz / .tgz / .tar.bz2 / .tbz2 / .tar.xz / .txz：7z 只解外层压缩得到 .tar，再解一层
        try:
            entries = list(outdir.iterdir())
        except OSError as exc:
            raise ConversionError(f"解压失败：无法读取输出目录（{outdir.name}）：{exc}")
        if (
            src_ext in _DOUBLE_EXTS
            and len(entries) == 1
            and entries[0].is_file()
            and entries[0].suffix.lower() == ".tar"
        ):
            tar_path = entries[0]
            ctx.log(f"检测到内层 tar，继续解包：{tar_path.name}")
            ctx.run([exe, "x", "-y", "-bsp0", "-bso0", f"-o{outdir}", str(tar_path)])
            ctx.check_cancel()
            try:
                tar_path.unlink()
            except OSError as exc:
                # 删除中间 tar 失败不算解压失败，只是输出目录里多一个 tar
                ctx.log(f"删除已解包的中间 tar 失败（不影响结果）：{_short(exc, 160)}")
        elif len(entries) == 1 and entries[0].is_file() and entries[0].suffix.lower() == ".tar":
            # 一些 7z 版本会直接解开两层：此时 entries 已是最终内容，不需要处理
            pass

        try:
            has_any = any(p for p in outdir.rglob("*"))
        except OSError as exc:
            raise ConversionError(f"解压后检查输出目录失败（{outdir.name}）：{exc}")
        if not has_any:
            raise ConversionError(
                f"解压后没有得到任何文件：{src.name}（压缩包可能为空，或格式不受支持）"
            )
        ctx.progress(0.99)
        return [outdir]

    @staticmethod
    def _unique_outdir(ctx, stem: str) -> Path:
        """在 scratch 下建一个不存在的输出子目录（绝不覆盖已有目录）。"""
        base = Path(ctx.scratch_dir) / (stem or "extracted")
        cand = base
        i = 1
        while cand.exists():
            cand = base.with_name(f"{base.name} ({i})")
            i += 1
        try:
            cand.mkdir(parents=True, exist_ok=False)
        except OSError as exc:
            raise ConversionError(f"无法创建解压输出目录（{cand.name}）：{exc}")
        return cand

    # ---------- 打包 zip ----------
    def _make_zip(self, job, ctx, exe):
        inputs = [Path(job.src)] + [Path(str(p)) for p in (job.extras or []) if str(p).strip()]
        files = []
        seen = set()
        for p in inputs:
            if not p.exists() or not p.is_file():
                raise ConversionError(f"要打包的文件不存在：{p}")
            key = os.path.normcase(str(p.resolve()))
            if key in seen:
                continue
            seen.add(key)
            files.append(p)
        if not files:
            raise ConversionError("没有可打包的文件")

        out = ctx.temp_out("zip")
        ctx.check_cancel()
        ctx.progress(0.1)
        cwd, names = self._zip_layout(ctx, files)
        cmd = [exe, "a", "-tzip", "-y", "-bsp0", "-bso0", str(out), "--", *names]
        ctx.log(f"打包：{len(names)} 个文件 → {out.name}")
        try:
            ctx.run(cmd, cwd=str(cwd))
        except BaseException:
            _unlink(out)
            raise
        ctx.check_cancel()
        if not out.exists() or out.stat().st_size == 0:
            _unlink(out)
            raise ConversionError(f"打包失败：未生成有效压缩包（{out.name}）")
        ctx.progress(0.99)
        return [out]

    def _zip_layout(self, ctx, files):
        """返回 (cwd, 包内相对路径列表)。

        优先找共同父目录（单文件用其所在目录）并以相对路径入包，避免把绝对路径写进 zip；
        跨盘符（commonpath 抛 ValueError）或相对路径校验不通过时，复制到 scratch 暂存目录后用
        去重后的短文件名打包。
        """
        resolved = [p.resolve() for p in files]
        cwd = None
        if len(resolved) == 1:
            cwd = resolved[0].parent
        else:
            try:
                common = Path(os.path.commonpath([str(p) for p in resolved]))
            except ValueError:
                common = None
            if common is not None:
                cwd = common if common.is_dir() else common.parent
        names = None
        if cwd is not None:
            try:
                rel = [p.relative_to(cwd) for p in resolved]
                # 双保险：每个相对路径必须在 cwd 之内，且解析后仍指向原文件
                ok = all(
                    ".." not in r.parts and (cwd / r).resolve() == p
                    for r, p in zip(rel, resolved)
                )
                if ok:
                    names = [str(r) for r in rel]
            except (ValueError, OSError):
                names = None
        if names:
            return cwd, names

        # 暂存目录：文件名去重（大小写不敏感，适配 Windows）
        stage = Path(ctx.unique_temp("stage"))
        try:
            stage.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise ConversionError(f"无法创建打包暂存目录：{exc}")
        staged = []
        used = set()
        for p in resolved:
            name = p.name
            stem, suffix = Path(name).stem, Path(name).suffix
            i = 1
            while name.lower() in used:
                name = f"{stem} ({i}){suffix}"
                i += 1
            used.add(name.lower())
            try:
                shutil.copy2(str(p), str(stage / name))
            except OSError as exc:
                raise ConversionError(f"暂存待打包文件失败（{p.name}）：{exc}")
            staged.append(name)
        ctx.log(f"文件不在同一父目录下，已暂存 {len(staged)} 个文件后再打包")
        return stage, staged
