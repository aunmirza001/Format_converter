import shutil
import subprocess
from functools import lru_cache
from pathlib import Path


AUDIO_EXTENSIONS = {
    ".aac",
    ".aif",
    ".aiff",
    ".flac",
    ".m4a",
    ".mp3",
    ".oga",
    ".ogg",
    ".opus",
    ".wav",
    ".wma",
}
VIDEO_EXTENSIONS = {
    ".3gp",
    ".avi",
    ".flv",
    ".m4v",
    ".mkv",
    ".mov",
    ".mp4",
    ".mpeg",
    ".mpg",
    ".webm",
    ".wmv",
}
ANIMATED_IMAGE_EXTENSIONS = {".avif", ".gif", ".png", ".webp"}

_AUDIO_TARGETS = {
    "MP3": (".mp3", ("-vn", "-c:a", "libmp3lame", "-q:a", "2"), "libmp3lame"),
    "WAV": (".wav", ("-vn", "-c:a", "pcm_s16le"), "pcm_s16le"),
    "FLAC": (".flac", ("-vn", "-c:a", "flac"), "flac"),
    "AAC": (".aac", ("-vn", "-c:a", "aac", "-b:a", "192k"), "aac"),
    "OGG": (".ogg", ("-vn", "-c:a", "libvorbis", "-q:a", "5"), "libvorbis"),
    "M4A": (".m4a", ("-vn", "-c:a", "aac", "-b:a", "192k"), "aac"),
    "AIFF": (".aiff", ("-vn", "-c:a", "pcm_s16be"), "pcm_s16be"),
    "WMA": (".wma", ("-vn", "-c:a", "wmav2"), "wmav2"),
}
_VIDEO_TARGETS = {
    "MP4": (
        ".mp4",
        ("-c:v", "libx264", "-preset", "medium", "-crf", "23", "-pix_fmt", "yuv420p",
         "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart"),
        {"libx264", "aac"},
    ),
    "MKV": (
        ".mkv",
        ("-c:v", "libx264", "-preset", "medium", "-crf", "23", "-c:a", "aac"),
        {"libx264", "aac"},
    ),
    "MOV": (
        ".mov",
        ("-c:v", "libx264", "-preset", "medium", "-crf", "23", "-c:a", "aac"),
        {"libx264", "aac"},
    ),
    "AVI": (
        ".avi",
        ("-c:v", "mpeg4", "-q:v", "5", "-c:a", "libmp3lame", "-q:a", "3"),
        {"mpeg4", "libmp3lame"},
    ),
    "WEBM": (
        ".webm",
        ("-c:v", "libvpx-vp9", "-crf", "30", "-b:v", "0", "-c:a", "libopus"),
        {"libvpx-vp9", "libopus"},
    ),
    "WMV": (
        ".wmv",
        ("-c:v", "wmv2", "-c:a", "wmav2"),
        {"wmv2", "wmav2"},
    ),
    "FLV": (
        ".flv",
        ("-c:v", "flv", "-c:a", "libmp3lame", "-q:a", "3"),
        {"flv", "libmp3lame"},
    ),
    "GIF": (".gif", ("-vf", "fps=12,scale=640:-1:flags=lanczos", "-loop", "0"), {"gif"}),
}
_ANIMATION_TARGETS = {
    "APNG": (".png", ("-plays", "0", "-f", "apng"), "apng"),
    "WEBP": (
        ".webp",
        ("-c:v", "libwebp_anim", "-loop", "0", "-lossless", "0", "-q:v", "80"),
        "libwebp_anim",
    ),
    "MP4": (
        ".mp4",
        ("-c:v", "libx264", "-preset", "medium", "-crf", "23", "-pix_fmt", "yuv420p",
         "-movflags", "+faststart"),
        "libx264",
    ),
    "WEBM": (
        ".webm",
        ("-c:v", "libvpx-vp9", "-crf", "30", "-b:v", "0"),
        "libvpx-vp9",
    ),
}


@lru_cache(maxsize=1)
def ffmpeg_path() -> str | None:
    return shutil.which("ffmpeg")


@lru_cache(maxsize=1)
def _available_encoders() -> frozenset[str]:
    executable = ffmpeg_path()
    if executable is None:
        return frozenset()
    result = subprocess.run(
        [executable, "-hide_banner", "-encoders"],
        capture_output=True,
        text=True,
        check=False,
        timeout=30,
    )
    if result.returncode:
        return frozenset()
    return frozenset(
        line.split()[1]
        for line in result.stdout.splitlines()
        if (
            len(line.split()) >= 2
            and line.split()[1] != "="
            and line.lstrip().startswith(("V", "A", "S"))
        )
    )


def has_ffmpeg() -> bool:
    return ffmpeg_path() is not None


@lru_cache(maxsize=128)
def _probe_streams(
    path: str, modified_time: float, size: int
) -> frozenset[str]:
    del modified_time, size
    executable = shutil.which("ffprobe")
    if executable is None:
        return frozenset()
    result = subprocess.run(
        [
            executable,
            "-v",
            "error",
            "-show_entries",
            "stream=codec_type",
            "-of",
            "csv=p=0",
            path,
        ],
        capture_output=True,
        text=True,
        check=False,
        timeout=30,
    )
    if result.returncode:
        return frozenset()
    return frozenset(line.strip() for line in result.stdout.splitlines())


def media_streams(source: Path) -> frozenset[str]:
    if not source.is_file():
        return frozenset()
    stat = source.stat()
    return _probe_streams(str(source.resolve()), stat.st_mtime, stat.st_size)


def is_audio_extension(extension: str) -> bool:
    return extension.casefold() in AUDIO_EXTENSIONS


def is_video_extension(extension: str) -> bool:
    return extension.casefold() in VIDEO_EXTENSIONS


def available_media_formats(
    extension: str, source: Path | None = None
) -> list[str]:
    encoders = _available_encoders()
    source_streams = media_streams(source) if source is not None else frozenset()
    if extension.casefold() in AUDIO_EXTENSIONS or (
        source_streams and "audio" in source_streams and "video" not in source_streams
    ):
        if source_streams and "audio" not in source_streams:
            return []
        return [
            name for name, (_, _, encoder) in _AUDIO_TARGETS.items()
            if encoder in encoders
        ]
    if extension.casefold() in VIDEO_EXTENSIONS or "video" in source_streams:
        if source_streams and "video" not in source_streams:
            return []
        formats = [
            name for name, (_, _, required) in _VIDEO_TARGETS.items()
            if required.issubset(encoders)
        ]
        if not source_streams or "audio" in source_streams:
            formats.extend(
                name for name, (_, _, encoder) in _AUDIO_TARGETS.items()
                if encoder in encoders and name in {"MP3", "WAV"}
            )
        return formats
    return []


def available_animation_formats() -> list[str]:
    encoders = _available_encoders()
    return [
        name for name, (_, _, encoder) in _ANIMATION_TARGETS.items()
        if encoder in encoders
    ]


def convert_media(
    source: Path,
    target_format: str,
    destination: Path,
) -> Path:
    executable = ffmpeg_path()
    if executable is None:
        raise ValueError("FFmpeg is required for audio and video conversion.")

    extension = source.suffix.casefold()
    format_name = target_format.upper()
    if extension in AUDIO_EXTENSIONS:
        target = _AUDIO_TARGETS.get(format_name)
        required_encoders = {target[2]} if target else set()
        mapping = ("-map", "0:a:0")
    elif extension in VIDEO_EXTENSIONS:
        target = _VIDEO_TARGETS.get(format_name)
        if target is None:
            target = _AUDIO_TARGETS.get(format_name)
            mapping = ("-map", "0:a:0")
            required_encoders = {target[2]} if target else set()
        else:
            mapping = ("-map", "0:v:0", "-map", "0:a:0?")
            required_encoders = target[2]
    elif extension in ANIMATED_IMAGE_EXTENSIONS:
        target = _ANIMATION_TARGETS.get(format_name)
        mapping = ("-map", "0:v:0")
        required_encoders = {target[2]} if target else set()
    else:
        raise ValueError(f"{source.name}: audio/video conversion isn't supported.")

    if target is None:
        raise ValueError(f"{source.name}: conversion to {format_name} isn't supported.")
    if not required_encoders.issubset(_available_encoders()):
        raise ValueError(f"FFmpeg doesn't have the encoder needed for {format_name}.")

    _, codec_options, _ = target
    command = [
        executable,
        "-hide_banner",
        "-loglevel",
        "error",
        "-y",
        "-i",
        str(source),
        *mapping,
        *codec_options,
        str(destination),
    ]
    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            check=False,
            timeout=1800,
        )
    except subprocess.TimeoutExpired as error:
        raise ValueError(f"{source.name}: FFmpeg conversion timed out.") from error
    if result.returncode:
        details = result.stderr.strip().splitlines()
        message = details[-1] if details else "FFmpeg conversion failed."
        if destination.exists():
            destination.unlink()
        raise ValueError(f"{source.name}: {message}")
    return destination
