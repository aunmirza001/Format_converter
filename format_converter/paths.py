from pathlib import Path


def available_path(directory: Path, stem: str, extension: str) -> Path:
    candidate = directory / f"{stem}{extension}"
    if not candidate.exists():
        return candidate

    index = 1
    while True:
        suffix = " (converted)" if index == 1 else f" (converted {index - 1})"
        candidate = directory / f"{stem}{suffix}{extension}"
        if not candidate.exists():
            return candidate
        index += 1


def output_path(source: Path, extension: str) -> Path:
    candidate = source.with_suffix(extension)
    if candidate.resolve() == source.resolve() or candidate.exists():
        return available_path(source.parent, source.stem, extension)
    return candidate
