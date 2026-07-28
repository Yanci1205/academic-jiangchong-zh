#!/usr/bin/env python3
"""Inspect DOCX paragraphs, runs, colors, and marked spans."""

from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document

from common import color_hex, is_green, is_red, save_json


def inspect(path: Path) -> dict:
    doc = Document(path)
    paragraphs = []
    totals = {"paragraphs": len(doc.paragraphs), "red_chars": 0, "green_chars": 0}

    for index, paragraph in enumerate(doc.paragraphs):
        runs = []
        red_text = []
        green_text = []
        cursor = 0
        for run_index, run in enumerate(paragraph.runs):
            color = color_hex(run)
            start = cursor
            cursor += len(run.text)
            red = is_red(color)
            green = is_green(color)
            if red:
                red_text.append(run.text)
                totals["red_chars"] += len(run.text)
            if green:
                green_text.append(run.text)
                totals["green_chars"] += len(run.text)
            runs.append(
                {
                    "index": run_index,
                    "text": run.text,
                    "start": start,
                    "end": cursor,
                    "color": color,
                    "red": red,
                    "green": green,
                    "bold": run.bold,
                    "italic": run.italic,
                }
            )
        paragraphs.append(
            {
                "index": index,
                "style": paragraph.style.name if paragraph.style else None,
                "text": paragraph.text,
                "red_text": "".join(red_text),
                "green_text": "".join(green_text),
                "runs": runs,
            }
        )

    return {"file": str(path.resolve()), "summary": totals, "paragraphs": paragraphs}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("input", type=Path)
    parser.add_argument("--output", "-o", type=Path, required=True)
    args = parser.parse_args()
    result = inspect(args.input)
    save_json(result, args.output)
    print(
        f"paragraphs={result['summary']['paragraphs']} "
        f"red_chars={result['summary']['red_chars']} "
        f"green_chars={result['summary']['green_chars']}"
    )
    print(args.output.resolve())


if __name__ == "__main__":
    main()

