#!/usr/bin/env python3
"""Validate native Word comment parts, anchors, labels, and expected counts."""

from __future__ import annotations

import argparse
import json
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

from common import load_json, save_json

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT = "http://schemas.openxmlformats.org/package/2006/content-types"
LABELS = {"建议保留", "高风险复查", "可继续降重", "需人工确认"}


def validate_comments(docx_path: Path, revisions_path: Path | None = None) -> dict:
    expected = []
    if revisions_path:
        spec = load_json(revisions_path)
        expected = [
            item["comment"]
            for item in spec.get("paragraphs", [])
            if item.get("comment")
        ]

    issues: list[str] = []
    counts: Counter[str] = Counter()
    with zipfile.ZipFile(docx_path) as archive:
        names = set(archive.namelist())
        required = {
            "word/comments.xml",
            "word/_rels/document.xml.rels",
            "[Content_Types].xml",
            "word/document.xml",
        }
        missing_parts = sorted(required - names)
        if expected and missing_parts:
            issues.append("missing_comment_parts")
            return _result(docx_path, expected, counts, issues, missing_parts)
        if "word/comments.xml" not in names:
            return _result(docx_path, expected, counts, issues, missing_parts)

        comments_root = ET.fromstring(archive.read("word/comments.xml"))
        document_root = ET.fromstring(archive.read("word/document.xml"))
        rels_root = ET.fromstring(archive.read("word/_rels/document.xml.rels"))
        types_root = ET.fromstring(archive.read("[Content_Types].xml"))

        comments = comments_root.findall(f"{{{W}}}comment")
        comment_ids = {node.get(f"{{{W}}}id") for node in comments}
        starts = {
            node.get(f"{{{W}}}id")
            for node in document_root.iter(f"{{{W}}}commentRangeStart")
        }
        ends = {
            node.get(f"{{{W}}}id")
            for node in document_root.iter(f"{{{W}}}commentRangeEnd")
        }
        refs = {
            node.get(f"{{{W}}}id")
            for node in document_root.iter(f"{{{W}}}commentReference")
        }

        for node in comments:
            text = "".join(t.text or "" for t in node.iter(f"{{{W}}}t")).strip()
            label = text.split("：", 1)[0].strip()
            counts[label] += 1
            if label not in LABELS:
                issues.append("invalid_comment_label")

        if not comment_ids.issubset(starts & ends & refs):
            issues.append("invalid_comment_anchors")
        if not any(
            rel.get("Type", "").endswith("/comments")
            for rel in rels_root.findall(f"{{{REL}}}Relationship")
        ):
            issues.append("missing_comments_relationship")
        if not any(
            item.get("PartName") == "/word/comments.xml"
            for item in types_root.findall(f"{{{CONTENT}}}Override")
        ):
            issues.append("missing_comments_content_type")
        if len(comments) != len(expected):
            issues.append("comment_count_mismatch")

    return _result(docx_path, expected, counts, issues, [])


def _result(path, expected, counts, issues, missing_parts):
    unique_issues = list(dict.fromkeys(issues))
    return {
        "document": str(path.resolve()),
        "expected_comments": len(expected),
        "actual_comments": sum(counts.values()),
        "counts_by_label": dict(counts),
        "has_human_confirmation": counts.get("需人工确认", 0) > 0,
        "structural_validation_passed": not unique_issues,
        "missing_parts": missing_parts,
        "issues": unique_issues,
        "passed": not unique_issues,
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("document", type=Path)
    parser.add_argument("--revisions", type=Path)
    parser.add_argument("--report", "-o", type=Path, required=True)
    args = parser.parse_args()
    result = validate_comments(args.document, args.revisions)
    save_json(result, args.report)
    print(json.dumps(result, ensure_ascii=False))
    if not result["passed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
