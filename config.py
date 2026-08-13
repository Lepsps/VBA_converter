"""Хранение и загрузка настроек приложения (API-ключ, модель, папка сохранения).

Настройки хранятся в JSON-файле в стандартной пользовательской папке конфигурации:
- Windows: %APPDATA%/VBAConverter/config.json
- Linux/macOS (для разработки и тестирования): ~/.config/VBAConverter/config.json
"""
from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass
from pathlib import Path

APP_DIR_NAME = "VBAConverter"
CONFIG_FILE_NAME = "config.json"

DEFAULT_MODEL = "gemini-3.6-flash"

AVAILABLE_MODELS = [
    "gemini-3.6-flash",
    "gemini-3.7-flash",
]


@dataclass
class AppConfig:
    api_key: str = ""
    model: str = DEFAULT_MODEL
    # Пустая строка означает "использовать рабочий стол по умолчанию"
    output_dir: str = ""

    def to_dict(self) -> dict:
        return asdict(self)


def get_config_dir() -> Path:
    """Возвращает папку для хранения конфигурации, создавая её при необходимости."""
    if os.name == "nt":
        base = os.environ.get("APPDATA") or str(Path.home())
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or str(Path.home() / ".config")
    config_dir = Path(base) / APP_DIR_NAME
    config_dir.mkdir(parents=True, exist_ok=True)
    return config_dir


def get_config_path() -> Path:
    return get_config_dir() / CONFIG_FILE_NAME


def load_config() -> AppConfig:
    path = get_config_path()
    if not path.exists():
        return AppConfig()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return AppConfig(
            api_key=data.get("api_key", ""),
            model=data.get("model", DEFAULT_MODEL),
            output_dir=data.get("output_dir", ""),
        )
    except (json.JSONDecodeError, OSError):
        return AppConfig()


def save_config(config: AppConfig) -> None:
    path = get_config_path()
    path.write_text(
        json.dumps(config.to_dict(), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
