from __future__ import annotations

import json
from pathlib import Path

DEFAULT_SETTINGS = {
    "theme": "flatly",
    "window_width": 1366,
    "window_height": 768,
    "last_specialty": "",
    "last_input_dir": "",
    "last_output_dir": "",
}


def get_settings_path() -> Path:
    return Path(__file__).resolve().parent / "settings.json"


def load_settings() -> dict:
    settings_path = get_settings_path()

    if not settings_path.exists():
        return DEFAULT_SETTINGS.copy()

    try:
        with open(settings_path, "r", encoding="utf-8") as file:
            data = json.load(file)

        settings = DEFAULT_SETTINGS.copy()
        settings.update(data)
        return settings

    except Exception:
        return DEFAULT_SETTINGS.copy()