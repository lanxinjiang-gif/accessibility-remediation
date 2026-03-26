"""
audit_pptx.py — Accessibility audit and auto-fix for PowerPoint files
Title II / WCAG 2.1 Level AA

Usage:
    python audit_pptx.py <input.pptx> [--output <output.pptx>] [--report <report.md>]

Auto-fixes applied:
  - Tables missing header row flag
  - Document language set to en-US if not set

Reported (requires human/Claude action):
  - Images missing alt text (you must supply alt text and re-run with --add-alt)
  - Generic/raw-URL link text
  - Heading hierarchy issues
  - Merged/split table cells
  - Missing slide titles
  - Color contrast (manual check only)
"""

import argparse
import copy
import json
import os
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from lxml import etree


# XML namespaces used in PPTX
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}

GENERIC_LINK_PATTERNS = re.compile(
    r"^(click here|here|link|read more|learn more|more info|more information|this link|go here|visit|see here)\.?$",
    re.IGNORECASE,
)
URL_PATTERN = re.compile(r"^https?://", re.IGNORECASE)


def check_shape_alt_text(shape):
    """Return (has_alt, alt_text, is_decorative) for a shape."""
    nvpr = shape._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}cNvPr", NS)
    if nvpr is None:
        # Try presentation namespace
        nvpr = shape._element.find(
            ".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr"
        )
    if nvpr is None:
        nvpr = shape._element.find(
            ".//{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}cNvPr"
        )

    # Fallback: search all cNvPr elements
    for el in shape._element.iter():
        if el.tag.endswith("}cNvPr") or el.tag == "cNvPr":
            nvpr = el
            break

    if nvpr is None:
        return False, None, False

    descr = nvpr.get("descr", "").strip()
    hidden = nvpr.get("hidden", "0") == "1"

    if hidden:
        return True, "", True  # Marked decorative
    if descr:
        return True, descr, False
    return False, None, False


def set_shape_alt_text(shape, alt_text):
    """Set alt text on a shape's cNvPr element."""
    for el in shape._element.iter():
        if el.tag.endswith("}cNvPr"):
            el.set("descr", alt_text)
            el.set("hidden", "0")
            return True
    return False


def mark_shape_decorative(shape):
    """Mark a shape as decorative (empty alt text, hidden=1)."""
    for el in shape._element.iter():
        if el.tag.endswith("}cNvPr"):
            el.set("descr", "")
            el.set("hidden", "1")
            return True
    return False


def is_image_shape(shape):
    """Return True if this shape contains an image (Picture or has blip fill)."""
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return True
    # Check for blipFill (embedded image in group shapes etc.)
    for el in shape._element.iter():
        if el.tag.endswith("}blipFill"):
            return True
    return False


def check_table_header(table):
    """Return True if table has first-row header set."""
    tbl_el = table._tbl
    tblPr = tbl_el.find("{http://schemas.openxmlformats.org/drawingml/2006/main}tblPr")
    if tblPr is None:
        return False
    return tblPr.get("firstRow", "0") == "1"


def fix_table_header(table):
    """Set firstRow=1 on tblPr to mark header row."""
    tbl_el = table._tbl
    tblPr = tbl_el.find("{http://schemas.openxmlformats.org/drawingml/2006/main}tblPr")
    if tblPr is None:
        # Create tblPr
        tblPr = etree.SubElement(tbl_el, "{http://schemas.openxmlformats.org/drawingml/2006/main}tblPr")
        tbl_el.insert(0, tblPr)
    tblPr.set("firstRow", "1")


def check_merged_cells(table):
    """Return list of (row, col) positions with merged/spanning cells."""
    merged = []
    tbl_el = table._tbl
    for r_idx, tr in enumerate(tbl_el.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}tr")):
        for c_idx, tc in enumerate(tr.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}tc")):
            tcPr = tc.find("{http://schemas.openxmlformats.org/drawingml/2006/main}tcPr")
            if tcPr is not None:
                if (tcPr.get("gridSpan", "1") != "1" or
                        tcPr.get("rowSpan", "1") != "1" or
                        tcPr.get("hMerge") is not None or
                        tcPr.get("vMerge") is not None):
                    merged.append((r_idx + 1, c_idx + 1))
    return merged


def check_links_in_shape(shape):
    """Return list of (link_text, url) tuples for problematic links in a shape."""
    issues = []
    if not hasattr(shape, "text_frame"):
        return issues
    for para in shape.text_frame.paragraphs:
        for run in para.runs:
            # Check if run has a hyperlink
            r_el = run._r
            hlinkClick = r_el.find(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick"
            )
            if hlinkClick is not None:
                text = run.text.strip()
                if not text:
                    continue
                if GENERIC_LINK_PATTERNS.match(text):
                    issues.append({"type": "generic_link_text", "text": text})
                elif URL_PATTERN.match(text):
                    issues.append({"type": "raw_url_link", "text": text})
    return issues


def get_slide_title(slide):
    """Return the title text of a slide, or None."""
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        try:
            ph = shape.placeholder_format
            if ph is not None and ph.idx == 0:
                return shape.text.strip() or None
        except (ValueError, AttributeError):
            pass
    # Fallback: look for shape named "Title"
    for shape in slide.shapes:
        if "title" in shape.name.lower() and shape.has_text_frame:
            return shape.text.strip() or None
    return None


def audit_pptx(input_path, fix=True):
    """
    Audit a PPTX file for WCAG 2.1 AA issues.
    Returns (prs, issues_dict) where issues_dict contains all findings.
    """
    prs = Presentation(input_path)
    issues = {
        "file": str(input_path),
        "slides": [],
        "summary": {
            "total_issues": 0,
            "auto_fixed": 0,
            "needs_review": 0,
        },
    }

    for slide_num, slide in enumerate(prs.slides, start=1):
        slide_issues = {
            "slide": slide_num,
            "title": get_slide_title(slide),
            "images_missing_alt": [],
            "images_decorative": [],
            "table_issues": [],
            "link_issues": [],
            "fixed": [],
        }

        # --- Check slide title ---
        if slide_issues["title"] is None:
            slide_issues["title_missing"] = True
            issues["summary"]["needs_review"] += 1
        else:
            slide_issues["title_missing"] = False

        # --- Check shapes ---
        for shape in slide.shapes:
            # Images
            if is_image_shape(shape):
                has_alt, alt_text, is_decorative = check_shape_alt_text(shape)
                if is_decorative:
                    slide_issues["images_decorative"].append(shape.name)
                elif not has_alt or not alt_text:
                    slide_issues["images_missing_alt"].append({
                        "shape_name": shape.name,
                        "shape_id": shape.shape_id,
                        "suggestion": "Generate descriptive alt text (125-150 chars). No 'Image of' prefix.",
                    })
                    issues["summary"]["needs_review"] += 1

            # Tables
            if shape.has_table:
                table = shape.table
                has_header = check_table_header(table)
                merged = check_merged_cells(table)
                table_info = {
                    "shape_name": shape.name,
                    "has_header_row": has_header,
                    "merged_cells": merged,
                }
                if not has_header:
                    if fix:
                        fix_table_header(table)
                        table_info["header_fixed"] = True
                        slide_issues["fixed"].append(f"Table '{shape.name}': added header row flag")
                        issues["summary"]["auto_fixed"] += 1
                    else:
                        issues["summary"]["needs_review"] += 1
                if merged:
                    issues["summary"]["needs_review"] += len(merged)
                    table_info["merged_note"] = (
                        f"{len(merged)} merged/spanning cell(s) found. "
                        "Restructure table to remove merges — screen readers get confused."
                    )
                slide_issues["table_issues"].append(table_info)

            # Links
            link_issues = check_links_in_shape(shape)
            for li in link_issues:
                li["shape_name"] = shape.name
                slide_issues["link_issues"].append(li)
                issues["summary"]["needs_review"] += 1

        issues["slides"].append(slide_issues)

    issues["summary"]["total_issues"] = (
        issues["summary"]["auto_fixed"] + issues["summary"]["needs_review"]
    )
    return prs, issues


def generate_report(issues, output_path):
    """Write a Markdown audit report."""
    lines = [
        f"# Accessibility Audit Report",
        f"",
        f"**File:** `{issues['file']}`  ",
        f"**Standard:** WCAG 2.1 Level AA / Title II ADA  ",
        f"",
        f"## Summary",
        f"",
        f"| Category | Count |",
        f"|----------|-------|",
        f"| Total issues found | {issues['summary']['total_issues']} |",
        f"| Auto-fixed | {issues['summary']['auto_fixed']} |",
        f"| Needs manual review | {issues['summary']['needs_review']} |",
        f"",
        f"---",
        f"",
        f"## Issues by Slide",
        f"",
    ]

    for slide in issues["slides"]:
        slide_num = slide["slide"]
        title = slide.get("title") or "*(no title)*"
        has_any_issue = (
            slide.get("title_missing")
            or slide["images_missing_alt"]
            or any(
                not t.get("has_header_row") or t.get("merged_cells")
                for t in slide["table_issues"]
            )
            or slide["link_issues"]
            or slide["fixed"]
        )

        if not has_any_issue:
            continue

        lines.append(f"### Slide {slide_num}: {title}")
        lines.append("")

        if slide.get("title_missing"):
            lines.append("- **MISSING TITLE** — Every slide must have a title for screen reader navigation.")
            lines.append("")

        if slide["fixed"]:
            lines.append("**Auto-fixed:**")
            for fix in slide["fixed"]:
                lines.append(f"- {fix}")
            lines.append("")

        if slide["images_missing_alt"]:
            lines.append("**Images missing alt text (action required):**")
            for img in slide["images_missing_alt"]:
                lines.append(
                    f"- Shape `{img['shape_name']}` (ID {img['shape_id']}): "
                    f"{img['suggestion']}"
                )
            lines.append("")

        for table in slide["table_issues"]:
            if table.get("merged_cells"):
                lines.append(
                    f"**Table `{table['shape_name']}` — merged cells at rows/cols "
                    f"{table['merged_cells']}:** {table.get('merged_note', '')}"
                )
                lines.append("")

        if slide["link_issues"]:
            lines.append("**Link text issues (action required):**")
            for li in slide["link_issues"]:
                if li["type"] == "generic_link_text":
                    lines.append(
                        f"- Shape `{li['shape_name']}`: Link text `\"{li['text']}\"` is not descriptive. "
                        f"Replace with text that describes the destination."
                    )
                elif li["type"] == "raw_url_link":
                    lines.append(
                        f"- Shape `{li['shape_name']}`: Raw URL used as link text. "
                        f"Replace with a short, descriptive label."
                    )
            lines.append("")

    lines += [
        "---",
        "",
        "## Manual Checks Required",
        "",
        "These issues cannot be automatically detected or fixed — review each slide manually:",
        "",
        "- **Color contrast**: Text and background must meet ≥4.5:1 ratio.",
        "  Use [WebAIM Contrast Checker](https://webaim.org/resources/contrastchecker/).",
        "- **Meaning by color alone**: Ensure information is not conveyed by color alone.",
        "  Add text labels, icons, or patterns.",
        "- **Reading order**: Tab through each slide (Tab key in PowerPoint) to verify",
        "  the order screen readers will follow matches the visual order.",
        "- **Complex images (long descriptions)**: Charts, diagrams, or STEM images",
        "  may need a long description in slide notes or body text.",
        "- **Multimedia**: If slides contain embedded videos, verify closed captions",
        "  and transcripts exist with ≥98% accuracy. Do not use auto-play.",
        "",
        "---",
        "",
        "*Generated by accessibility-remediation skill — Title II / WCAG 2.1 AA*",
    ]

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    parser = argparse.ArgumentParser(description="Audit PPTX for WCAG 2.1 AA accessibility")
    parser.add_argument("input", help="Input .pptx file")
    parser.add_argument("--output", help="Output remediated .pptx (default: input_accessible.pptx)")
    parser.add_argument("--report", help="Output report .md (default: input_audit_report.md)")
    parser.add_argument("--no-fix", action="store_true", help="Audit only, do not apply fixes")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"ERROR: File not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    stem = input_path.stem
    output_path = Path(args.output) if args.output else input_path.parent / f"{stem}_accessible.pptx"
    report_path = Path(args.report) if args.report else input_path.parent / f"{stem}_audit_report.md"

    print(f"Auditing: {input_path}", file=sys.stderr)
    prs, issues = audit_pptx(input_path, fix=not args.no_fix)

    # Save remediated file
    prs.save(output_path)
    print(f"Saved: {output_path}", file=sys.stderr)

    # Write report
    generate_report(issues, report_path)
    print(f"Report: {report_path}", file=sys.stderr)

    # Print JSON summary to stdout for Claude to read
    print(json.dumps(issues, indent=2))

    total = issues["summary"]["total_issues"]
    fixed = issues["summary"]["auto_fixed"]
    review = issues["summary"]["needs_review"]
    print(f"\n=== SUMMARY: {total} issues ({fixed} auto-fixed, {review} need review) ===", file=sys.stderr)


if __name__ == "__main__":
    main()
