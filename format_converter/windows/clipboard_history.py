from __future__ import annotations

from dataclasses import dataclass

from PIL import Image


@dataclass(frozen=True)
class ClipboardEntry:
    kind: str
    label: str
    value: str | tuple[str, ...] | Image.Image
    identity: str
    clipboard_formats: tuple[tuple[int, bytes | str], ...] = ()


class ClipboardHistory:
    def __init__(self, limit: int = 5) -> None:
        if limit < 1:
            raise ValueError("Clipboard history limit must be positive.")
        self.limit = limit
        self._entries: list[ClipboardEntry] = []

    @property
    def entries(self) -> tuple[ClipboardEntry, ...]:
        return tuple(self._entries)

    def add(self, entry: ClipboardEntry) -> bool:
        changed = not self._entries or self._entries[0].identity != entry.identity
        self._entries = [
            entry,
            *(item for item in self._entries if item.identity != entry.identity),
        ][: self.limit]
        return changed

    def clear(self) -> None:
        self._entries.clear()
