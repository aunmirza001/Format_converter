import math
from collections.abc import Sequence

from converter import FORMATS, available_formats


def format_at(
    dx: float,
    dy: float,
    inner_radius: float = 60,
    outer_radius: float = 180,
    formats: Sequence[str] | None = None,
) -> str | None:
    format_names = list(formats) if formats is not None else list(FORMATS)
    if not format_names:
        return None

    distance = math.hypot(dx, dy)
    if distance < inner_radius or distance > outer_radius:
        return None

    angle = math.degrees(math.atan2(-dy, dx))
    index = int(((angle + 90) % 360) / (360 / len(format_names)))
    return format_names[index]
