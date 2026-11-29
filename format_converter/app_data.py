import os
from pathlib import Path


def app_data_directory() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    root = (
        Path(local_app_data)
        if local_app_data
        else Path.home() / "AppData" / "Local"
    )
    directory = root / "FormatConverter"
    directory.mkdir(parents=True, exist_ok=True)
    return directory
