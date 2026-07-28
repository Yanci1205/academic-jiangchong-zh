#!/usr/bin/env python3
"""Build a reviewable fact ledger for selected DOCX paragraphs."""

from __future__ import annotations

import argparse
import re
from pathlib import Path

from docx import Document

from common import save_json


NUMBER_RE = re.compile(r"\d+(?:\.\d+)?(?:%|年|月|日|米|平方米|个|座|项)?")
FIGURE_RE = re.compile(r"图\s*\d+(?:[-—–]\d+)?")
QUOTED_RE = re.compile(r"[“《]([^”》]{2,40})[”》]")


def parse_indexes(value: str) -> list[int]:
    indexes = set()
    for part in value.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start, end = (int(item) for item in part.split("-", 1))
            indexes.update(range(start, end + 1))
        else:
            indexes.add(int(part))
    return sorted(indexes)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("input", type=Path)
    parser.add_argument("--paragraphs", required=True, help="Indexes such as 10-15,18,21")
    parser.add_argument("--output", "-o", type=Path, required=True)
    args = parser.parse_args()

    doc = Document(args.input)
    indexes = parse_indexes(args.paragraphs)
    text = "\n".join(
        doc.paragraphs[index].text for index in indexes if 0 <= index < len(doc.paragraphs)
    )
    payload = {
        "source": str(args.input.resolve()),
        "paragraph_indexes": indexes,
        "must_preserve": [],
        "auto_candidates": {
            "numbers_and_units": sorted(set(NUMBER_RE.findall(text))),
            "figure_labels": sorted({re.sub(r"\s+", "", item) for item in FIGURE_RE.findall(text)}),
            "quoted_names_or_titles": sorted(set(QUOTED_RE.findall(text))),
        },
        "allowed_added_numbers": [],
        "allowed_missing_numbers": [],
        "review_required": [
            "Add names, places, institutions, technical terms, steps, materials, components, states, and causal limits to must_preserve.",
            "Do not start rewriting until the fact ledger is reviewed.",
        ],
    }
    save_json(payload, args.output)
    print(args.output.resolve())


if __name__ == "__main__":
    main()
