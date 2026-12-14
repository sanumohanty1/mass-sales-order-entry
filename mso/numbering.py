"""Order numbers: <initials><YYYYMMDD><sequence from 100>, remembered per initials and day."""
from __future__ import annotations

import datetime as dt
import json
import re
from pathlib import Path

START = 100


def clean_initials(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]", "", str(text or "")).upper()


class OrderNumberer:
    def __init__(self, initials: str, store: Path | None = None, today=None):
        self.initials = clean_initials(initials)
        self.store = Path(store) if store else None
        self._today = today or dt.date.today
        self._mem: dict = {}

    def _load(self) -> dict:
        if not self.store:
            return self._mem
        try:
            return json.loads(self.store.read_text(encoding="utf-8"))
        except (FileNotFoundError, ValueError):
            return {}

    def _save(self, data: dict) -> None:
        if not self.store:
            self._mem = data
            return
        tmp = self.store.with_suffix(".tmp")
        tmp.write_text(json.dumps(data, indent=2), encoding="utf-8")
        tmp.replace(self.store)

    def peek(self) -> str:
        """The next number, without using it up."""
        day = self._today().strftime("%Y%m%d")
        rec = self._load().get(self.initials) or {}
        seq = rec["last"] + 1 if rec.get("date") == day else START
        return f"{self.initials}{day}{seq}"

    def next(self) -> str:
        """Use up and return the next number. Saved straight away so a crash never reuses one."""
        day = self._today().strftime("%Y%m%d")
        data = self._load()
        rec = data.get(self.initials) or {}
        seq = rec["last"] + 1 if rec.get("date") == day else START
        data[self.initials] = {"date": day, "last": seq}
        self._save(data)
        return f"{self.initials}{day}{seq}"
