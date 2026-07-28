#!/usr/bin/env python3
"""Detect maximal normalized character spans shared by revised and source text."""

from __future__ import annotations

import argparse
from collections import defaultdict
from pathlib import Path

from common import clean_text, protected_phrases, read_text_source, save_json


def source_index(paragraphs: list[dict], n: int):
    index = defaultdict(list)
    cleaned = {}
    for paragraph in paragraphs:
        text = clean_text(paragraph["text"])
        cleaned[paragraph["index"]] = text
        for pos in range(max(0, len(text) - n + 1)):
            index[text[pos : pos + n]].append((paragraph["index"], pos))
    return index, cleaned


def is_protected(span: str, phrases: list[str]) -> bool:
    clean_phrases = [clean_text(item) for item in phrases]
    return any(span in phrase or phrase in span for phrase in clean_phrases if phrase)


def detect(revised: list[dict], source: list[dict], n: int, protected: list[str]):
    index, source_clean = source_index(source, n)
    results = []
    seen = set()

    for paragraph in revised:
        text = clean_text(paragraph["text"])
        pos = 0
        while pos <= len(text) - n:
            seed = text[pos : pos + n]
            best = None
            for source_para, source_pos in index.get(seed, []):
                candidate = source_clean[source_para]
                length = n
                while (
                    pos + length < len(text)
                    and source_pos + length < len(candidate)
                    and text[pos + length] == candidate[source_pos + length]
                ):
                    length += 1
                if best is None or length > best["length"]:
                    best = {
                        "revised_paragraph": paragraph["index"],
                        "source_paragraph": source_para,
                        "span": text[pos : pos + length],
                        "length": length,
                    }
            if best:
                key = (
                    best["revised_paragraph"],
                    best["source_paragraph"],
                    best["span"],
                )
                if key not in seen:
                    best["classification"] = (
                        "protected" if is_protected(best["span"], protected) else "review"
                    )
                    results.append(best)
                    seen.add(key)
                pos += best["length"]
            else:
                pos += 1
    return sorted(results, key=lambda item: (-item["length"], item["revised_paragraph"]))


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("revised", type=Path)
    parser.add_argument("source", type=Path)
    parser.add_argument("--min-length", type=int, default=7)
    parser.add_argument("--protected", type=Path)
    parser.add_argument("--output", "-o", type=Path, required=True)
    args = parser.parse_args()
    if args.min_length < 2:
        parser.error("--min-length must be at least 2")

    results = detect(
        read_text_source(args.revised),
        read_text_source(args.source),
        args.min_length,
        protected_phrases(args.protected),
    )
    payload = {
        "revised": str(args.revised.resolve()),
        "source": str(args.source.resolve()),
        "min_length": args.min_length,
        "summary": {
            "total": len(results),
            "review": sum(item["classification"] == "review" for item in results),
            "protected": sum(item["classification"] == "protected" for item in results),
        },
        "matches": results,
    }
    save_json(payload, args.output)
    print(
        f"total={payload['summary']['total']} "
        f"review={payload['summary']['review']} "
        f"protected={payload['summary']['protected']}"
    )
    print(args.output.resolve())


if __name__ == "__main__":
    main()

