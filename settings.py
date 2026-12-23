"""Local settings from config.toml. That file is in .gitignore and is never committed.

Copy config.example.toml to config.toml and fill in what you need. Every value is optional:
a command-line option wins over config.toml, and config.toml wins over the built-in default.
"""

import tomllib
from pathlib import Path

HERE = Path(__file__).resolve().parent
CONFIG_FILE = HERE / "config.toml"


def load() -> dict:
    if not CONFIG_FILE.exists():
        return {}
    with open(CONFIG_FILE, "rb") as f:
        return tomllib.load(f)


def get(config: dict, section: str, key: str, default=None):
    value = config.get(section, {}).get(key)
    return default if value in (None, "") else value


def path(config: dict, key: str, default: str) -> Path:
    # Relative paths in config.toml are relative to this folder.
    p = Path(get(config, "paths", key, default)).expanduser()
    return p if p.is_absolute() else HERE / p
