#!/usr/bin/env python3
"""Apply paragraph-level revision specifications to a copy of a DOCX."""

from __future__ import annotations

import argparse
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.shared import RGBColor

from common import BLACK, BLUE, PURPLE, load_json, save_json


NAMED_COLORS = {"black": BLACK, "blue": BLUE, "purple": PURPLE}
COMMENT_LABELS = {"建议保留", "高风险复查", "可继续降重", "需人工确认"}


def find_source_rpr(paragraph, text: str):
    for run in paragraph.runs:
        if text and text in run.text and run._r.rPr is not None:
            return deepcopy(run._r.rPr)
    return None


def clear_run_text(paragraph) -> None:
    for run in paragraph.runs:
        for text_node in run._r.xpath(".//w:t"):
            text_node.text = ""


def add_segment(paragraph, segment: dict):
    text = str(segment.get("text", ""))
    color = str(segment.get("color", "blue")).lower()
    run = paragraph.add_run(text)

    if color == "preserve":
        rpr = find_source_rpr(paragraph, text)
        if rpr is not None:
            if run._r.rPr is not None:
                run._r.remove(run._r.rPr)
            run._r.insert(0, rpr)
    else:
        value = NAMED_COLORS.get(color, color.lstrip("#").upper())
        if len(value) != 6:
            raise ValueError(f"Invalid color: {color}")
        run.font.color.rgb = RGBColor.from_string(value)

    if "bold" in segment:
        run.bold = bool(segment["bold"])
    if "italic" in segment:
        run.italic = bool(segment["italic"])
    return run


def apply(input_path: Path, spec_path: Path, output_path: Path) -> dict:
    doc = Document(input_path)
    spec = load_json(spec_path)
    changed = []
    units = spec.get("units", [])
    if not units:
        raise ValueError("Revision spec must define at least one scoped unit.")
    unit_indexes = {
        int(index)
        for unit in units
        for index in unit.get("paragraph_indexes", [])
    }
    paragraph_indexes = {
        int(item["index"]) for item in spec.get("paragraphs", [])
    }
    unscoped = sorted(paragraph_indexes - unit_indexes)
    if unscoped:
        raise ValueError(f"Changed paragraphs are not assigned to a unit: {unscoped}")

    for item in spec.get("paragraphs", []):
        comment = item.get("comment")
        if item.get("requires_comment") and not comment:
            raise ValueError(
                f"Paragraph {item.get('index')} is a risk item and must define comment."
            )
        if comment:
            label = str(comment.get("label", "")).strip()
            body = str(comment.get("text", "")).strip()
            if label not in COMMENT_LABELS:
                raise ValueError(
                    f"Paragraph {item.get('index')} has invalid comment label: {label}"
                )
            if not body:
                raise ValueError(
                    f"Paragraph {item.get('index')} has an empty comment text."
                )

    for item in spec.get("paragraphs", []):
        index = int(item["index"])
        if index < 0 or index >= len(doc.paragraphs):
            raise IndexError(f"Paragraph index out of range: {index}")
        paragraph = doc.paragraphs[index]
        original_text = paragraph.text
        original_runs = list(paragraph.runs)
        preserve_rpr = {
            run.text: deepcopy(run._r.rPr)
            for run in original_runs
            if run.text and run._r.rPr is not None
        }
        clear_run_text(paragraph)
        new_runs = []
        for segment in item.get("segments", []):
            text = str(segment.get("text", ""))
            run = paragraph.add_run(text)
            color = str(segment.get("color", "blue")).lower()
            if color == "preserve":
                rpr = preserve_rpr.get(text)
                if rpr is not None:
                    if run._r.rPr is not None:
                        run._r.remove(run._r.rPr)
                    run._r.insert(0, deepcopy(rpr))
            else:
                value = NAMED_COLORS.get(color, color.lstrip("#").upper())
                if len(value) != 6:
                    raise ValueError(f"Invalid color: {color}")
                run.font.color.rgb = RGBColor.from_string(value)
            if "bold" in segment:
                run.bold = bool(segment["bold"])
            if "italic" in segment:
                run.italic = bool(segment["italic"])
            new_runs.append(run)

        comment = item.get("comment")
        if comment and new_runs:
            label = str(comment.get("label", "")).strip()
            body = str(comment.get("text", "")).strip()
            text = f"{label}：{body}" if label else body
            anchor_runs = new_runs
            anchor_text = str(comment.get("anchor_text", "")).strip()
            if anchor_text:
                matching = [run for run in new_runs if anchor_text in run.text]
                if not matching:
                    raise ValueError(
                        f"Paragraph {index} comment anchor_text was not found: {anchor_text}"
                    )
                anchor_runs = matching
            doc.add_comment(
                runs=anchor_runs,
                text=text,
                author=str(comment.get("author", "Codex")),
                initials=str(comment.get("initials", "CX")),
            )
        changed.append(
            {
                "index": index,
                "before_chars": len(original_text),
                "after_chars": len(paragraph.text),
            }
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    comments = [
        {
            "paragraph_index": int(item["index"]),
            "label": str(item["comment"]["label"]).strip(),
            "text": str(item["comment"]["text"]).strip(),
            "anchor_text": str(item["comment"].get("anchor_text", "")).strip(),
        }
        for item in spec.get("paragraphs", [])
        if item.get("comment")
    ]
    manifest_path = output_path.with_suffix(".comments.json")
    save_json(
        {
            "document": str(output_path.resolve()),
            "total_comments": len(comments),
            "comments": comments,
        },
        manifest_path,
    )
    return {
        "changed_paragraphs": changed,
        "output": str(output_path.resolve()),
        "comment_manifest": str(manifest_path.resolve()),
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("input", type=Path)
    parser.add_argument("revisions", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.input.resolve() == args.output.resolve():
        parser.error("Output must differ from input; the source DOCX is never overwritten.")
    result = apply(args.input, args.revisions, args.output)
    print(f"changed_paragraphs={len(result['changed_paragraphs'])}")
    print(result["output"])
    print(result["comment_manifest"])


if __name__ == "__main__":
    main()
