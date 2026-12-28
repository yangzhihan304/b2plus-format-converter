"""FFmpeg 适配器：视频/音频互转、视频 → GIF、从视频提取音频。

- ffmpeg 通过 resolve_exe("ffmpeg", ["ffmpeg", "ffmpeg.exe"], []) 定位（配置项 engine_paths.ffmpeg 优先）；
- 所有外部命令都用参数列表经 ctx.run 执行，绝不 shell；取消/超时由 run_command 终止子进程；
- 不解析转码进度：开始 progress(0.2)，成功后 progress(0.99)。

编码预设（v1 简化，保守转码，确保可播放）：
- 视频 → mp4/mov：libx264 preset medium crf 20 yuv420p + aac 192k
- 视频 → mkv   ：libx264 preset veryfast crf 20 yuv420p + aac 192k
- 视频 → webm  ：libvpx-vp9 crf 32 + libopus 96k；失败退回 libvpx + libvorbis
- 视频 → avi   ：mpeg4 q5 + libmp3lame
- 视频 → gif   ：fps=12, scale=480:-1:flags=lanczos（-an）
- 任意 → 音频 / 音频 → 音频：-vn + 对应编码器
"""
from __future__ import annotations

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

VIDEO_EXTS = ("mp4", "mov", "mkv", "webm", "avi", "flv", "wmv", "m4v", "ts", "3gp", "mpg", "mpeg")
AUDIO_EXTS = ("mp3", "wav", "flac", "m4a", "aac", "ogg", "opus", "wma")

_VIDEO_SOURCE_TARGETS = {
    "mp4", "mkv", "mov", "webm", "avi", "gif",
    "mp3", "wav", "flac", "m4a", "aac", "ogg", "opus",
}
_AUDIO_SOURCE_TARGETS = {"mp3", "wav", "flac", "m4a", "aac", "ogg", "opus", "wma"}

# 目标为音频（视频→音频 / 音频→音频）时统一加 -vn
_AUDIO_CODEC_ARGS = {
    "mp3": ["-vn", "-c:a", "libmp3lame", "-b:a", "192k"],
    "wav": ["-vn", "-c:a", "pcm_s16le"],
    "flac": ["-vn", "-c:a", "flac"],
    "m4a": ["-vn", "-c:a", "aac", "-b:a", "192k"],
    "aac": ["-vn", "-c:a", "aac", "-b:a", "192k"],
    "ogg": ["-vn", "-c:a", "libvorbis", "-q:a", "4"],
    "opus": ["-vn", "-c:a", "libopus", "-b:a", "128k"],
    "wma": ["-vn", "-c:a", "wmav2", "-b:a", "192k"],
}

# 视频 → 视频
_VIDEO_CODEC_ARGS = {
    "mp4": [
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-pix_fmt", "yuv420p",
        "-c:a", "aac", "-b:a", "192k",
    ],
    "mov": [
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-pix_fmt", "yuv420p",
        "-c:a", "aac", "-b:a", "192k",
    ],
    "mkv": [
        "-c:v", "libx264", "-preset", "veryfast", "-crf", "20", "-pix_fmt", "yuv420p",
        "-c:a", "aac", "-b:a", "192k",
    ],
    "avi": ["-c:v", "mpeg4", "-q:v", "5", "-c:a", "libmp3lame", "-q:a", "4"],
    "gif": ["-vf", "fps=12,scale=480:-1:flags=lanczos", "-an"],
    "webm": [
        "-c:v", "libvpx-vp9", "-b:v", "0", "-crf", "32",
        "-c:a", "libopus", "-b:a", "96k",
    ],
}

# webm 首选参数失败时的保守退回（VP8 + Vorbis）
_WEBM_FALLBACK = ["-c:v", "libvpx", "-b:v", "2M", "-c:a", "libvorbis", "-q:a", "5"]


def _short(exc, limit: int = 300) -> str:
    text = str(exc).replace("\r", " ").replace("\n", " ").strip()
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path) -> None:
    try:
        Path(path).unlink()
    except OSError:
        pass


def _find_ffmpeg():
    return resolve_exe("ffmpeg", ["ffmpeg", "ffmpeg.exe"], [])


@register
class FFmpegEngine(EngineAdapter):
    id = "ffmpeg"
    name = "FFmpeg"
    priority = 10
    capabilities = {
        **{ext: set(_VIDEO_SOURCE_TARGETS) for ext in VIDEO_EXTS},
        **{ext: set(_AUDIO_SOURCE_TARGETS) for ext in AUDIO_EXTS},
    }

    # ---------- 可用性 ----------
    def available(self):
        exe = _find_ffmpeg()
        if not exe:
            return (
                False,
                "未找到 ffmpeg。请安装 FFmpeg 并加入 PATH，或在“设置→引擎路径”中填写 ffmpeg 的完整路径后重启程序。",
                "",
            )
        ver = probe_version(exe, ["-version"])
        if not ver:
            return (
                False,
                f"无法运行 ffmpeg -version（{exe}）。请确认该文件是可正常执行的 FFmpeg，或在“设置→引擎路径”中重新指定。",
                "",
            )
        return True, "", ver

    # ---------- 入口 ----------
    def convert(self, job, ctx):
        ctx.check_cancel()
        exe = _find_ffmpeg()
        if not exe:
            raise ConversionError(
                "未找到 ffmpeg。请安装 FFmpeg 并加入 PATH，或在“设置→引擎路径”中填写 ffmpeg 的完整路径后重启程序。"
            )
        src = Path(job.src)
        if not src.exists() or not src.is_file():
            raise ConversionError(f"输入文件不存在：{src}")
        target = (job.target or "").strip().lower().lstrip(".")
        src_ext = (job.ext or src.suffix.lstrip(".")).lower()
        is_video_src = src_ext in VIDEO_EXTS

        if target in _AUDIO_SOURCE_TARGETS:
            # 视频→音频 或 音频→音频
            codec_args = list(_AUDIO_CODEC_ARGS[target])
        elif target in _VIDEO_CODEC_ARGS:
            if not is_video_src:
                raise ConversionError(f"音频文件不能直接转换为视频格式 {target}：{src.name}")
            codec_args = list(_VIDEO_CODEC_ARGS[target])
        else:
            raise ConversionError(f"FFmpeg 引擎不支持的目标格式：{target or '(未指定)'}")

        out = ctx.temp_out(target)
        base_cmd = [
            exe, "-hide_banner", "-loglevel", "error", "-nostdin", "-y", "-i", str(src),
        ]
        cmd = base_cmd + codec_args + [str(out)]
        ctx.progress(0.2)
        ctx.check_cancel()
        ctx.log(f"FFmpeg：{src.name} → {target}")

        if target == "webm":
            try:
                self._run(ctx, cmd, out)
            except ConversionError as first:
                ctx.check_cancel()
                ctx.log(
                    "libvpx-vp9 / libopus 转码失败，改用 libvpx / libvorbis 重试："
                    + _short(first, 200)
                )
                ctx.progress(0.25)
                fallback_cmd = base_cmd + list(_WEBM_FALLBACK) + [str(out)]
                try:
                    self._run(ctx, fallback_cmd, out)
                except ConversionError as second:
                    _unlink(out)
                    raise ConversionError(
                        "WebM 转码失败：当前 FFmpeg 可能缺少 libvpx-vp9 / libopus 编码器，"
                        "且备用 libvpx / libvorbis 也不可用。请安装完整版 FFmpeg 或在“设置→引擎路径”中更换。"
                        f"错误：{_short(second, 600)}"
                    )
        else:
            self._run(ctx, cmd, out)

        ctx.check_cancel()
        if not out.exists() or out.stat().st_size == 0:
            _unlink(out)
            raise ConversionError(f"FFmpeg 执行完成但未生成有效输出文件：{out.name}")
        ctx.progress(0.99)
        return [out]

    @staticmethod
    def _run(ctx, cmd, out: Path) -> None:
        """执行一条 ffmpeg 命令；失败/取消时清掉可能留下的半截输出再抛出。"""
        try:
            ctx.run(cmd)
        except BaseException:
            _unlink(out)
            raise
