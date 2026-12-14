"""Save instance settings in the user's profile; the password goes to Windows Credential Manager."""
from __future__ import annotations

import json
import os
from pathlib import Path

import keyring

SERVICE = "MassSalesOrderEntry"


def config_dir() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home() / ".config")
    p = Path(base) / "MassSalesOrderEntry"
    p.mkdir(parents=True, exist_ok=True)
    return p


def config_file() -> Path:
    return config_dir() / "settings.json"


DEFAULTS = {
    "base_url": "",
    "username": "",
    "initials": "",
    "source_system": "OPS",
    "currency": "USD",
    "default_uom": "Each",
    "last_folder": "",
}


def load() -> dict:
    data = dict(DEFAULTS)
    try:
        data.update(json.loads(config_file().read_text(encoding="utf-8")))
    except (FileNotFoundError, ValueError):
        pass
    data["password"] = ""
    if data.get("username"):
        try:
            data["password"] = keyring.get_password(SERVICE, data["username"]) or ""
        except Exception:
            data["password"] = ""
    return data


def save(data: dict) -> None:
    password = data.get("password", "")
    stored = {k: data.get(k, v) for k, v in DEFAULTS.items()}
    config_file().write_text(json.dumps(stored, indent=2), encoding="utf-8")
    if stored["username"] and password:
        keyring.set_password(SERVICE, stored["username"], password)


def forget_password(username: str) -> None:
    try:
        keyring.delete_password(SERVICE, username)
    except Exception:
        pass


def sequence_file() -> Path:
    return config_dir() / "order_sequence.json"
