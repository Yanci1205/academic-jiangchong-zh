#!/usr/bin/env python3
"""Validate color boundaries, scoped character budgets, and protected facts."""

from __future__ import annotations

import argparse
import re
from pathlib import Path

from docx import Document

from common import BLUE, PURPLE, color_hex, is_red, load_json, protected_phrases, save_json
from validate_comments import validate_comments


CONTEXT_REASONS = {"句法不可拆分", "修复语病", "指代衔接", "标点调整"}


def context_edits(item, original, revised):
    """Check context spans at their output offsets even across split runs."""
    offset = 0
    edits = []
    valid = True
    colors = []
    for run in revised.runs:
        colors.extend([color_hex(run)] * len(run.text))
    output = revised.text
    for segment in item.get("segments", []):
        text = segment.get("text", "")
        end = offset + len(text)
        color = str(segment.get("color", "blue")).lower().lstrip("#")
        purple = color in ("purple", PURPLE.lower())
        if purple or "context_reason" in segment:
            reason = segment.get("context_reason")
            before = segment.get("before")
            rgb = PURPLE if purple else BLUE
            valid &= bool(reason in CONTEXT_REASONS and before and before in original
                          and text and text != before and output[offset:end] == text
                          and colors[offset:end] == [rgb] * len(text))
            edits.append(dict(paragraph=int(item["index"]), start=offset, before=before,
                              after=text, reason=reason, color=rgb))
        elif color != "preserve" and PURPLE in colors[offset:end]:
            valid = False
        offset = end
    return edits, valid


def validate(
    original_path: Path,
    revised_path: Path,
    revisions_path: Path | None,
    protected_path: Path | None,
    minimum_ratio: float,
    maximum_ratio: float,
    facts_path: Path | None,
    strict_character_budget: bool = False,
) -> dict:
    original = Document(original_path)
    revised = Document(revised_path)
    original_text = "\n".join(p.text for p in original.paragraphs)
    revised_text = "\n".join(p.text for p in revised.paragraphs)
    changed_indexes = set()
    preserve_segments = []
    units = []
    semantic_review = {}
    context_changes = []
    invalid_context = []
    source = original.paragraphs
    output = revised.paragraphs

    if revisions_path:
        spec = load_json(revisions_path)
        semantic_review = spec.get("semantic_review", {})
        for item in spec.get("paragraphs", []):
            index = int(item["index"])
            changed_indexes.add(index)
            if 0 <= index < min(len(source), len(output)):
                edits, valid = context_edits(item, source[index].text, output[index])
                context_changes.extend(edits)
                if not valid:
                    invalid_context.append(index)
            preserve_segments.extend(
                str(segment.get("text", ""))
                for segment in item.get("segments", [])
                if str(segment.get("color", "")).lower() == "preserve"
            )
        for unit in spec.get("units", []):
            indexes = {int(index) for index in unit.get("paragraph_indexes", [])}
            if indexes:
                units.append(
                    {
                        "name": str(unit.get("name", "unnamed_unit")),
                        "indexes": indexes,
                        "minimum_ratio": float(unit.get("minimum_ratio", minimum_ratio)),
                        "maximum_ratio": float(unit.get("maximum_ratio", maximum_ratio)),
                    }
                )


    if changed_indexes and not units:
        units.append(
            {
                "name": "changed_scope",
                "indexes": changed_indexes,
                "minimum_ratio": minimum_ratio,
                "maximum_ratio": maximum_ratio,
            }
        )

    red_runs = []
    blue_chars = 0
    for paragraph_index, paragraph in enumerate(revised.paragraphs):
        for run_index, run in enumerate(paragraph.runs):
            color = color_hex(run)
            if is_red(color) and run.text.strip():
                red_runs.append(
                    {
                        "paragraph": paragraph_index,
                        "run": run_index,
                        "text": run.text[:80],
                        "color": color,
                    }
                )
            if color == BLUE:
                blue_chars += len(run.text)

    untouched_changes = []
    if revisions_path:
        common_length = min(len(original.paragraphs), len(revised.paragraphs))
        untouched_changes.extend(range(common_length, max(len(original.paragraphs), len(revised.paragraphs))))
        for index in range(common_length):
            if index not in changed_indexes and original.paragraphs[index].text != revised.paragraphs[index].text:
                untouched_changes.append(index)

    facts_spec = load_json(facts_path) if facts_path else {}
    required_facts = [str(item) for item in facts_spec.get("must_preserve", [])]
    protected = protected_phrases(protected_path) + preserve_segments + required_facts
    missing_protected = [
        phrase for phrase in protected if phrase and phrase in original_text and phrase not in revised_text
    ]
    ratio = len(revised_text) / max(1, len(original_text))

    unit_results = []
    for unit in units:
        original_chars = sum(
            len(original.paragraphs[index].text)
            for index in unit["indexes"]
            if 0 <= index < len(original.paragraphs)
        )
        revised_chars = sum(
            len(revised.paragraphs[index].text)
            for index in unit["indexes"]
            if 0 <= index < len(revised.paragraphs)
        )
        unit_ratio = revised_chars / max(1, original_chars)
        unit_results.append(
            {
                "name": unit["name"],
                "paragraph_indexes": sorted(unit["indexes"]),
                "original_chars": original_chars,
                "revised_chars": revised_chars,
                "character_ratio": round(unit_ratio, 4),
                "minimum_ratio": unit["minimum_ratio"],
                "maximum_ratio": unit["maximum_ratio"],
                "passed": unit["minimum_ratio"] <= unit_ratio <= unit["maximum_ratio"],
            }
        )

    number_pattern = re.compile(r"\d+(?:\.\d+)?")
    figure_pattern = re.compile(r"图\s*\d+(?:[-—–]\d+)?")
    scope_indexes = changed_indexes or set(range(min(len(original.paragraphs), len(revised.paragraphs))))
    original_scope_text = "\n".join(
        original.paragraphs[index].text
        for index in sorted(scope_indexes)
        if 0 <= index < len(original.paragraphs)
    )
    revised_scope_text = "\n".join(
        revised.paragraphs[index].text
        for index in sorted(scope_indexes)
        if 0 <= index < len(revised.paragraphs)
    )
    original_numbers = set(number_pattern.findall(original_scope_text))
    revised_numbers = set(number_pattern.findall(revised_scope_text))
    original_figures = {re.sub(r"\s+", "", item) for item in figure_pattern.findall(original_scope_text)}
    revised_figures = {re.sub(r"\s+", "", item) for item in figure_pattern.findall(revised_scope_text)}
    missing_numbers = sorted(original_numbers - revised_numbers)
    added_numbers = sorted(revised_numbers - original_numbers)
    missing_figures = sorted(original_figures - revised_figures)
    added_figures = sorted(revised_figures - original_figures)

    allowed_added_numbers = {str(item) for item in facts_spec.get("allowed_added_numbers", [])}
    allowed_missing_numbers = {str(item) for item in facts_spec.get("allowed_missing_numbers", [])}
    missing_numbers = [item for item in missing_numbers if item not in allowed_missing_numbers]
    added_numbers = [item for item in added_numbers if item not in allowed_added_numbers]
    fact_coverage_issues = []
    for fact in facts_spec.get("facts", []):
        count = int(fact.get("coverage_count", len(fact.get("covered_in", []))))
        if count < 1:
            fact_coverage_issues.append(
                {"fact_id": fact.get("fact_id"), "issue": "not_covered"}
            )
        if count > 1 and not str(fact.get("purpose", "")).strip():
            fact_coverage_issues.append(
                {"fact_id": fact.get("fact_id"), "issue": "repeated_without_purpose"}
            )

    comment_result = (
        validate_comments(revised_path, revisions_path) if revisions_path else None
    )
    issues = []
    warnings = []
    if invalid_context:
        issues.append("invalid_context_markup")
    if red_runs:
        issues.append("residual_red_text")
    if revisions_path and untouched_changes:
        issues.append("unlisted_paragraph_changes")
    if missing_protected:
        issues.append("missing_protected_text")
    if any(not unit["passed"] for unit in unit_results):
        if strict_character_budget:
            issues.append("scoped_character_budget_failed")
        else:
            warnings.append("scoped_character_budget_review")
    if missing_numbers:
        issues.append("missing_numbers_in_changed_scope")
    if added_numbers:
        issues.append("added_numbers_in_changed_scope")
    if missing_figures:
        issues.append("missing_figures_in_changed_scope")
    if added_figures:
        issues.append("added_figures_in_changed_scope")
    if revisions_path and changed_indexes and blue_chars == 0:
        issues.append("no_blue_revision_text")
    if revisions_path and not (
        semantic_review.get("completed") is True
        and semantic_review.get("passed") is True
    ):
        issues.append("semantic_review_incomplete_or_failed")
    if fact_coverage_issues:
        issues.append("fact_coverage_failed")
    if comment_result and not comment_result["passed"]:
        issues.append("comment_validation_failed")

    return {
        "original": str(original_path.resolve()),
        "revised": str(revised_path.resolve()),
        "context_changes": context_changes,
        "invalid_context_paragraphs": invalid_context,
        "summary": {
            "original_chars": len(original_text),
            "revised_chars": len(revised_text),
            "character_ratio": round(ratio, 4),
            "blue_chars": blue_chars,
            "residual_red_runs": len(red_runs),
            "unlisted_paragraph_changes": len(untouched_changes),
            "missing_protected": len(missing_protected),
            "failed_character_units": sum(not unit["passed"] for unit in unit_results),
            "missing_numbers": len(missing_numbers),
            "added_numbers": len(added_numbers),
            "missing_figures": len(missing_figures),
            "added_figures": len(added_figures),
            "fact_coverage_issues": len(fact_coverage_issues),
            "total_comments": comment_result["actual_comments"] if comment_result else 0,
            "comments_by_label": comment_result["counts_by_label"] if comment_result else {},
            "has_human_confirmation": (
                comment_result["has_human_confirmation"] if comment_result else False
            ),
            "comment_structure_passed": (
                comment_result["structural_validation_passed"] if comment_result else True
            ),
        },
        "warnings": warnings,
        "strict_character_budget": strict_character_budget,
        "issues": issues,
        "details": {
            "red_runs": red_runs,
            "untouched_changes": untouched_changes,
            "missing_protected": missing_protected,
            "character_units": unit_results,
            "missing_numbers": missing_numbers,
            "added_numbers": added_numbers,
            "missing_figures": missing_figures,
            "added_figures": added_figures,
            "fact_coverage_issues": fact_coverage_issues,
            "semantic_review": semantic_review,
            "comments": comment_result,
        },
        "passed": not issues,
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("original", type=Path)
    parser.add_argument("revised", type=Path)
    parser.add_argument("--revisions", type=Path)
    parser.add_argument("--protected", type=Path)
    parser.add_argument("--minimum-character-ratio", type=float, default=0.98)
    parser.add_argument("--maximum-character-ratio", type=float, default=1.05)
    parser.add_argument("--strict-character-budget", action="store_true",
                        help="Fail validation when a unit falls outside its length range.")
    parser.add_argument("--facts", type=Path)
    parser.add_argument("--report", "-o", type=Path, required=True)
    args = parser.parse_args()
    result = validate(
        args.original,
        args.revised,
        args.revisions,
        args.protected,
        args.minimum_character_ratio,
        args.maximum_character_ratio,
        args.facts,
        strict_character_budget=args.strict_character_budget,
    )
    save_json(result, args.report)
    print(f"passed={result['passed']} issues={','.join(result['issues']) or 'none'}")
    if result["warnings"]:
        print("warnings=" + ",".join(result["warnings"]))
    print(args.report.resolve())
    if not result["passed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
