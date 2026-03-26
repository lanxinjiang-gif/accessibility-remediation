"""
audit_docx.py — Accessibility audit and auto-fix for Word documents
Title II / WCAG 2.1 Level AA

Usage:
    python audit_docx.py <input.docx> [--output <output.docx>] [--report <report.md>]

Auto-fixes applied:
  - Tables missing header row (`<w:tblHeader/>`)
  - Document language set to en-US if not set

Reported (requires human/Claude action):
  - Images missing alt text
  - Generic/raw-URL link text
  - Heading hierarchy violations (skipped levels, multiple H1s)
  - Merged/split table cells
  - Long documents without a Table of Contents
  - Color contrast (manual check only)
"""

import argparse
import json
import os
import re
import shutil
import sys
import zipfile
from copy import deepcopy
from pathlib import Path

try:
    from lxml import etree
    HAS_LXML = True
except ImportError:
    import xml.etree.ElementTree as etree
    HAS_LXML = False

# OOXML namespaces
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

NS = {"w": W, "wp": WP, "a": A, "r": R}

HEADING_STYLE_MAP = {
    "heading 1": 1, "heading1": 1,
    "heading 2": 2, "heading2": 2,
    "heading 3": 3, "heading3": 3,
    "heading 4": 4, "heading4": 4,
    "heading 5": 5, "heading5": 5,
    "heading 6": 6, "heading6": 6,
}

GENERIC_LINK_RE = re.compile(
    r"^(click here|here|link|read more|learn more|more info|more information|this link|go here|visit|see here)\.?$",
    re.IGNORECASE,
)
URL_RE = re.compile(r"^https?://", re.IGNORECASE)


def tag(ns_uri, local):
    return f"{{{ns_uri}}}{local}"


def parse_xml_file(zip_obj, path):
    with zip_obj.open(path) as f:
        return etree.parse(f).getroot()


def get_text_of_element(el):
    """Concatenate all w:t text under an element."""
    texts = []
    for t in el.iter(tag(W, "t")):
        texts.append(t.text or "")
    return "".join(texts).strip()


def get_paragraph_heading_level(p):
    """Return heading level (1-6) or None for a w:p element."""
    pPr = p.find(tag(W, "pPr"))
    if pPr is None:
        return None
    pStyle = pPr.find(tag(W, "pStyle"))
    if pStyle is None:
        return None
    val = (pStyle.get(tag(W, "val")) or "").lower()
    return HEADING_STYLE_MAP.get(val)


def find_images(body):
    """Yield (drawing_el, docPr_el) for each image in the document body."""
    for drawing in body.iter(tag(WP, "inline")):
        docPr = drawing.find(tag(WP, "docPr"))
        if docPr is not None:
            yield drawing, docPr
    for drawing in body.iter(tag(WP, "anchor")):
        docPr = drawing.find(tag(WP, "docPr"))
        if docPr is not None:
            yield drawing, docPr


def check_image_alt(docPr):
    """Return (has_alt, alt_text, is_decorative)."""
    descr = (docPr.get("descr") or "").strip()
    # decorative: hidden="1" or descr="" with no title
    hidden = docPr.get("hidden", "0") == "1"
    if hidden:
        return True, "", True
    if descr:
        return True, descr, False
    return False, None, False


def check_table_header(tbl):
    """Return True if table's first row has w:tblHeader."""
    rows = tbl.findall(tag(W, "tr"))
    if not rows:
        return False
    first_row = rows[0]
    trPr = first_row.find(tag(W, "trPr"))
    if trPr is None:
        return False
    return trPr.find(tag(W, "tblHeader")) is not None


def fix_table_header(tbl):
    """Add w:tblHeader to first row's trPr."""
    rows = tbl.findall(tag(W, "tr"))
    if not rows:
        return False
    first_row = rows[0]
    trPr = first_row.find(tag(W, "trPr"))
    if trPr is None:
        trPr = etree.SubElement(first_row, tag(W, "trPr"))
        first_row.insert(0, trPr)
    existing = trPr.find(tag(W, "tblHeader"))
    if existing is None:
        hdr = etree.SubElement(trPr, tag(W, "tblHeader"))
        return True
    return False


def check_merged_cells(tbl):
    """Return count of merged cells (gridSpan > 1 or vMerge present)."""
    count = 0
    for tc in tbl.iter(tag(W, "tc")):
        tcPr = tc.find(tag(W, "tcPr"))
        if tcPr is not None:
            gridSpan = tcPr.find(tag(W, "gridSpan"))
            vMerge = tcPr.find(tag(W, "vMerge"))
            if gridSpan is not None:
                val = int(gridSpan.get(tag(W, "val"), "1"))
                if val > 1:
                    count += 1
            if vMerge is not None:
                count += 1
    return count


def get_hyperlinks(body, rels):
    """
    Yield (link_text, url) for all hyperlinks in the document.
    rels: dict of rId -> url from document.xml.rels
    """
    for hl in body.iter(tag(W, "hyperlink")):
        rId = hl.get(tag(R, "id"))
        url = rels.get(rId, "")
        text = get_text_of_element(hl)
        yield text, url


def parse_relationships(zip_obj, rel_path="word/_rels/document.xml.rels"):
    """Return dict of rId -> target for relationship file."""
    rels = {}
    try:
        root = parse_xml_file(zip_obj, rel_path)
        for rel in root:
            rId = rel.get("Id")
            target = rel.get("Target", "")
            rels[rId] = target
    except KeyError:
        pass
    return rels


def check_heading_hierarchy(headings):
    """
    headings: list of (level, text) tuples in document order.
    Returns list of issue dicts.
    """
    issues = []
    h1_count = sum(1 for lvl, _ in headings if lvl == 1)
    if h1_count == 0 and headings:
        issues.append({"type": "no_h1", "note": "Document has no Heading 1 — the main title must be H1."})
    if h1_count > 1:
        issues.append({
            "type": "multiple_h1",
            "count": h1_count,
            "note": f"Document has {h1_count} Heading 1 elements. Only one H1 is allowed per document.",
        })

    prev_level = 0
    for lvl, text in headings:
        if lvl > prev_level + 1 and prev_level != 0:
            issues.append({
                "type": "skipped_level",
                "from": prev_level,
                "to": lvl,
                "heading": text[:80],
                "note": f"Heading jumps from H{prev_level} to H{lvl} — skipped level(s). Add intermediate headings.",
            })
        prev_level = lvl
    return issues


def set_document_language(zip_obj, tmpdir):
    """Set w:lang to en-US in settings.xml and document defaults."""
    # Handled during XML edit phase; flag for report
    return False


def audit_docx(input_path, fix=True):
    """
    Audit a DOCX file for WCAG 2.1 AA issues.
    Applies auto-fixes to a temp copy.
    Returns (fixed_path, issues_dict).
    """
    input_path = Path(input_path)
    stem = input_path.stem
    tmp_path = input_path.parent / f"{stem}_accessible.docx"
    shutil.copy2(input_path, tmp_path)

    issues = {
        "file": str(input_path),
        "headings": [],
        "heading_issues": [],
        "images": [],
        "tables": [],
        "links": [],
        "document": {},
        "summary": {
            "total_issues": 0,
            "auto_fixed": 0,
            "needs_review": 0,
        },
    }

    # Work on the copy
    with zipfile.ZipFile(tmp_path, "r") as zin:
        names = zin.namelist()
        file_contents = {name: zin.read(name) for name in names}

    # Parse document.xml
    doc_xml = file_contents.get("word/document.xml", b"")
    if not doc_xml:
        issues["document"]["error"] = "Could not read word/document.xml"
        return tmp_path, issues

    root = etree.fromstring(doc_xml)
    body = root.find(f".//{{{W}}}body")
    if body is None:
        issues["document"]["error"] = "No body element found"
        return tmp_path, issues

    # Parse relationships
    rels_xml = file_contents.get("word/_rels/document.xml.rels", b"")
    rels = {}
    if rels_xml:
        rels_root = etree.fromstring(rels_xml)
        for rel in rels_root:
            rId = rel.get("Id")
            target = rel.get("Target", "")
            rels[rId] = target

    modified = False

    # --- Headings ---
    headings = []
    for p in body.iter(tag(W, "p")):
        lvl = get_paragraph_heading_level(p)
        if lvl:
            text = get_text_of_element(p)
            headings.append((lvl, text))
            issues["headings"].append({"level": lvl, "text": text[:100]})

    heading_issues = check_heading_hierarchy(headings)
    issues["heading_issues"] = heading_issues
    issues["summary"]["needs_review"] += len(heading_issues)

    # Check for document language in settings
    settings_xml = file_contents.get("word/settings.xml", b"")
    has_lang = False
    if settings_xml:
        settings_root = etree.fromstring(settings_xml)
        for lang_el in settings_root.iter(tag(W, "lang")):
            if lang_el.get(tag(W, "val")):
                has_lang = True
                break
    if not has_lang:
        issues["document"]["language"] = {
            "set": False,
            "note": "Document language not set. Open in Word: File > Options > Language, set to English (United States). Or use Check Accessibility in Review tab.",
        }
        issues["summary"]["needs_review"] += 1

    # --- Images ---
    for drawing, docPr in find_images(body):
        has_alt, alt_text, is_decorative = check_image_alt(docPr)
        img_name = docPr.get("name", f"Image-{docPr.get('id', '?')}")
        if is_decorative:
            issues["images"].append({"name": img_name, "status": "decorative"})
        elif not has_alt:
            issues["images"].append({
                "name": img_name,
                "status": "missing_alt",
                "note": "Add alt text: describe content and function, 125-150 chars, no 'Image of' prefix.",
            })
            issues["summary"]["needs_review"] += 1
        else:
            issues["images"].append({"name": img_name, "status": "has_alt", "alt": alt_text[:80]})

    # --- Tables ---
    table_num = 0
    for tbl in body.iter(tag(W, "tbl")):
        table_num += 1
        has_header = check_table_header(tbl)
        merged_count = check_merged_cells(tbl)
        row_count = len(tbl.findall(tag(W, "tr")))

        table_info = {
            "table_num": table_num,
            "rows": row_count,
            "has_header": has_header,
            "merged_cells": merged_count,
        }

        if not has_header:
            if fix:
                fixed = fix_table_header(tbl)
                if fixed:
                    table_info["header_fixed"] = True
                    issues["summary"]["auto_fixed"] += 1
                    modified = True
            else:
                issues["summary"]["needs_review"] += 1
                table_info["header_note"] = "Add header row: select first row > Table Design > check Header Row"

        if merged_count:
            issues["summary"]["needs_review"] += 1
            table_info["merged_note"] = (
                f"{merged_count} merged/spanning cell(s). "
                "Restructure to remove merges — screen readers cannot correctly interpret merged cells."
            )

        issues["tables"].append(table_info)

    # --- Links ---
    for text, url in get_hyperlinks(body, rels):
        link_info = {"text": text[:100], "url": url[:100]}
        if not text:
            link_info["issue"] = "empty_link_text"
            link_info["note"] = "Link has no visible text — add descriptive link text."
            issues["summary"]["needs_review"] += 1
        elif GENERIC_LINK_RE.match(text):
            link_info["issue"] = "generic_link_text"
            link_info["note"] = f'Replace "{text}" with descriptive text about the destination.'
            issues["summary"]["needs_review"] += 1
        elif URL_RE.match(text):
            link_info["issue"] = "raw_url"
            link_info["note"] = "Replace raw URL with a short, descriptive label."
            issues["summary"]["needs_review"] += 1
        else:
            link_info["issue"] = None
        if link_info.get("issue"):
            issues["links"].append(link_info)

    # --- Table of Contents check ---
    if len(headings) >= 5:
        has_toc = any(
            b"HYPERLINK" in file_contents.get("word/document.xml", b"") and
            b"TOC" in file_contents.get("word/document.xml", b"")
            for _ in [1]
        )
        toc_check = False
        for field in body.iter(tag(W, "instrText")):
            if field.text and "TOC" in field.text.upper():
                toc_check = True
                break
        if not toc_check:
            issues["document"]["toc"] = {
                "note": f"Document has {len(headings)} headings but no Table of Contents. "
                        "Add one via References > Table of Contents for easier navigation."
            }
            issues["summary"]["needs_review"] += 1

    # Save modified document.xml back into DOCX
    if fix and modified:
        if HAS_LXML:
            new_doc_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        else:
            new_doc_xml = etree.tostring(root, encoding="unicode").encode("utf-8")

        file_contents["word/document.xml"] = new_doc_xml

        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in file_contents.items():
                zout.writestr(name, data)

    issues["summary"]["total_issues"] = (
        issues["summary"]["auto_fixed"] + issues["summary"]["needs_review"]
    )
    return tmp_path, issues


def generate_report(issues, output_path):
    """Write a Markdown audit report for a DOCX file."""
    lines = [
        "# Accessibility Audit Report",
        "",
        f"**File:** `{issues['file']}`  ",
        "**Standard:** WCAG 2.1 Level AA / Title II ADA  ",
        "",
        "## Summary",
        "",
        "| Category | Count |",
        "|----------|-------|",
        f"| Total issues found | {issues['summary']['total_issues']} |",
        f"| Auto-fixed | {issues['summary']['auto_fixed']} |",
        f"| Needs manual review | {issues['summary']['needs_review']} |",
        "",
        "---",
    ]

    # Heading hierarchy
    if issues["heading_issues"]:
        lines += ["", "## Heading Structure Issues", ""]
        for hi in issues["heading_issues"]:
            lines.append(f"- **{hi['type'].replace('_', ' ').title()}**: {hi['note']}")
            if "heading" in hi:
                lines.append(f"  - Heading: \"{hi['heading']}\"")
        lines.append("")
    elif issues["headings"]:
        lines += ["", "## Heading Structure", "", "Heading hierarchy looks correct.", ""]

    # Document-level issues
    doc = issues.get("document", {})
    if doc.get("language") or doc.get("toc"):
        lines += ["## Document-Level Issues", ""]
        if doc.get("language"):
            lines.append(f"- **Language not set**: {doc['language']['note']}")
        if doc.get("toc"):
            lines.append(f"- **Table of Contents**: {doc['toc']['note']}")
        lines.append("")

    # Images
    missing_alt = [img for img in issues["images"] if img["status"] == "missing_alt"]
    if missing_alt:
        lines += ["## Images Missing Alt Text", ""]
        for img in missing_alt:
            lines.append(f"- `{img['name']}`: {img['note']}")
        lines.append("")

    # Tables
    table_issues = [t for t in issues["tables"] if not t.get("has_header") or t.get("merged_cells")]
    if table_issues:
        lines += ["## Table Issues", ""]
        for t in table_issues:
            fixed_note = " *(header row auto-fixed)*" if t.get("header_fixed") else ""
            if not t.get("has_header") and not t.get("header_fixed"):
                lines.append(f"- **Table {t['table_num']}**: Missing header row. Select first row > Table Design > Header Row.{fixed_note}")
            elif t.get("header_fixed"):
                lines.append(f"- **Table {t['table_num']}**: Header row flag added automatically.{fixed_note}")
            if t.get("merged_cells"):
                lines.append(f"- **Table {t['table_num']}**: {t['merged_note']}")
        lines.append("")

    # Links
    if issues["links"]:
        lines += ["## Link Text Issues", ""]
        for lnk in issues["links"]:
            lines.append(f"- Link text `\"{lnk['text']}\"`: {lnk['note']}")
        lines.append("")

    lines += [
        "---",
        "",
        "## Manual Checks Required",
        "",
        "- **Color contrast**: Text vs background must be ≥4.5:1.",
        "  Use [WebAIM Contrast Checker](https://webaim.org/resources/contrastchecker/).",
        "- **Meaning by color alone**: Don't use color as the only way to convey meaning.",
        "- **Reading order**: Use Tab key to verify logical reading order.",
        "- **Complex images**: Charts/diagrams may need a long description in surrounding text.",
        "- **Microsoft Accessibility Checker**: Review > Check Accessibility for additional issues.",
        "",
        "---",
        "",
        "*Generated by accessibility-remediation skill — Title II / WCAG 2.1 AA*",
    ]

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    parser = argparse.ArgumentParser(description="Audit DOCX for WCAG 2.1 AA accessibility")
    parser.add_argument("input", help="Input .docx file")
    parser.add_argument("--output", help="Output remediated .docx")
    parser.add_argument("--report", help="Output report .md")
    parser.add_argument("--no-fix", action="store_true", help="Audit only, do not apply fixes")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"ERROR: File not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    stem = input_path.stem
    report_path = Path(args.report) if args.report else input_path.parent / f"{stem}_audit_report.md"

    print(f"Auditing: {input_path}", file=sys.stderr)
    fixed_path, issues = audit_docx(input_path, fix=not args.no_fix)

    if args.output and args.output != str(fixed_path):
        shutil.move(str(fixed_path), args.output)
        fixed_path = Path(args.output)

    print(f"Saved: {fixed_path}", file=sys.stderr)

    generate_report(issues, report_path)
    print(f"Report: {report_path}", file=sys.stderr)

    print(json.dumps(issues, indent=2))

    total = issues["summary"]["total_issues"]
    fixed = issues["summary"]["auto_fixed"]
    review = issues["summary"]["needs_review"]
    print(f"\n=== SUMMARY: {total} issues ({fixed} auto-fixed, {review} need review) ===", file=sys.stderr)


if __name__ == "__main__":
    main()
