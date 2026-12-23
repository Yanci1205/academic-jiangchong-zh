#!/usr/bin/env python3
"""Shared helpers for the academic-rewrite-zh skill."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from docx import Document


BLUE = "0070C0"
PURPLE = "7030A0"
BLACK = "000000"
RED_NAMES = {"FF0000", "F12828", "F39800", "RED"}
GREEN_NAMES = {"00B050", "008000", "GREEN"}
IGNORED_RE = re.compile(
    r"[\s\u3000，。；：、！？（）《》〈〉“”‘’【】\[\]"
    r",.;:!?()\"'\-—…0-9A-Za-z]+"
)


def load_json(path: str | Path) -> Any:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def save_json(data: Any, path: str | Path) -> None:
    Path(path).write_text(
        json.dumps(data, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def color_hex(run) -> str | None:
    value = run.font.color.rgb
    return str(value).upper() if value else None


def is_red(color: str | None) -> bool:
    if not color:
        return False
    color = color.upper()
    if color in RED_NAMES:
        return True
    if len(color) != 6:
        return False
    try:
        red, green, blue = (int(color[i : i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return False
    return red > 180 and green < 160 and blue < 100


def is_green(color: str | None) -> bool:
    if not color:
        return False
    color = color.upper()
    if color in GREEN_NAMES:
        return True
    if len(color) != 6:
        return False
    try:
        red, green, blue = (int(color[i : i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return False
    return green > 110 and green > red * 1.25 and green > blue * 1.05


def clean_text(text: str) -> str:
    return IGNORED_RE.sub("", text)


def read_text_source(path: str | Path) -> list[dict[str, Any]]:
    path = Path(path)
    if path.suffix.lower() == ".docx":
        doc = Document(path)
        return [
            {"index": index, "text": paragraph.text}
            for index, paragraph in enumerate(doc.paragraphs)
            if paragraph.text.strip()
        ]
    text = path.read_text(encoding="utf-8", errors="replace")
    return [
        {"index": index, "text": line}
        for index, line in enumerate(text.splitlines())
        if line.strip()
    ]


def protected_phrases(path: str | Path | None) -> list[str]:
    if not path:
        return []
    value = load_json(path)
    if isinstance(value, list):
        return [str(item) for item in value]
    if isinstance(value, dict):
        items = value.get("phrases", [])
        return [str(item) for item in items]
    raise ValueError("Protected JSON must be a list or an object with a 'phrases' list.")

