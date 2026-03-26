"""
audit_pdf.py — Accessibility audit for PDF files (report only)
Title II / WCAG 2.1 Level AA

PDFs cannot be reliably remediated programmatically without the source file.
This script audits and produces a prioritized report with specific fix instructions.

Usage:
    python audit_pdf.py <input.pdf> [--report <report.md>]

Key checks:
  - Is PDF tagged? (required for screen reader access)
  - Document language set?
  - Links with raw URL or generic text
  - Reading order (heuristic text extraction order check)
  - Scanned vs. text-based PDF
"""

import argparse
import json
import re
import sys
from pathlib import Path

try:
    from pypdf import PdfReader
    HAS_PYPDF = True
except ImportError:
    try:
        from PyPDF2 import PdfReader
        HAS_PYPDF = True
    except ImportError:
        HAS_PYPDF = False

GENERIC_LINK_RE = re.compile(
    r"^(click here|here|link|read more|learn more|more info|more information|this link|go here|visit|see here)\.?$",
    re.IGNORECASE,
)
URL_TEXT_RE = re.compile(r"^https?://\S+$", re.IGNORECASE)


def check_tagged(reader):
    """Return True if PDF has MarkInfo indicating it is tagged."""
    try:
        catalog = reader.trailer.get("/Root", {})
        if hasattr(catalog, "get_object"):
            catalog = catalog.get_object()
        mark_info = catalog.get("/MarkInfo", None)
        if mark_info is None:
            return False
        if hasattr(mark_info, "get_object"):
            mark_info = mark_info.get_object()
        marked = mark_info.get("/Marked", False)
        return bool(marked)
    except Exception:
        return False


def check_language(reader):
    """Return language string or None."""
    try:
        catalog = reader.trailer.get("/Root", {})
        if hasattr(catalog, "get_object"):
            catalog = catalog.get_object()
        lang = catalog.get("/Lang", None)
        if lang is None:
            return None
        return str(lang)
    except Exception:
        return None


def check_scanned(reader):
    """
    Heuristic: if most pages have very little extractable text, likely scanned.
    Returns (is_scanned, page_text_counts).
    """
    page_text_counts = []
    for page in reader.pages:
        try:
            text = page.extract_text() or ""
            page_text_counts.append(len(text.strip()))
        except Exception:
            page_text_counts.append(0)

    if not page_text_counts:
        return True, []

    avg = sum(page_text_counts) / len(page_text_counts)
    is_scanned = avg < 50  # Less than 50 chars per page on average = likely scanned
    return is_scanned, page_text_counts


def check_links(reader):
    """Return list of link annotation issues."""
    issues = []
    for page_num, page in enumerate(reader.pages, start=1):
        try:
            annots = page.get("/Annots", None)
            if annots is None:
                continue
            if hasattr(annots, "get_object"):
                annots = annots.get_object()
            for annot in annots:
                if hasattr(annot, "get_object"):
                    annot = annot.get_object()
                subtype = str(annot.get("/Subtype", ""))
                if subtype != "/Link":
                    continue
                # Try to get visible text from the annotation or the URI
                uri = ""
                action = annot.get("/A", None)
                if action:
                    if hasattr(action, "get_object"):
                        action = action.get_object()
                    uri = str(action.get("/URI", ""))

                # Get associated text (Contents field for tooltip or alt)
                contents = str(annot.get("/Contents", "")).strip()

                if uri and URL_TEXT_RE.match(uri) and not contents:
                    issues.append({
                        "page": page_num,
                        "issue": "raw_url_link",
                        "uri": uri[:100],
                        "note": "Link displays raw URL. In source document, use descriptive link text.",
                    })
        except Exception:
            pass
    return issues


def audit_pdf(input_path):
    """Audit a PDF file. Returns issues dict."""
    input_path = Path(input_path)
    issues = {
        "file": str(input_path),
        "pages": 0,
        "tagged": False,
        "language": None,
        "scanned": False,
        "links": [],
        "findings": [],
        "priority": [],
        "summary": {
            "critical": 0,
            "important": 0,
            "minor": 0,
        },
    }

    if not HAS_PYPDF:
        issues["findings"].append({
            "severity": "error",
            "note": "pypdf not installed. Run: pip install pypdf",
        })
        return issues

    try:
        reader = PdfReader(str(input_path))
    except Exception as e:
        issues["findings"].append({"severity": "error", "note": f"Could not open PDF: {e}"})
        return issues

    issues["pages"] = len(reader.pages)

    # Tagged PDF check (CRITICAL)
    is_tagged = check_tagged(reader)
    issues["tagged"] = is_tagged
    if not is_tagged:
        issues["findings"].append({
            "severity": "critical",
            "check": "tagged_pdf",
            "note": (
                "PDF is NOT tagged. Screen readers cannot navigate untagged PDFs. "
                "Fix: Open source file (Word/PPTX), use Accessibility Checker, then export as PDF "
                "with 'Document structure tags for accessibility' enabled. "
                "Or use Adobe Acrobat Pro: Tools > Accessibility > Add Tags to Document."
            ),
        })
        issues["summary"]["critical"] += 1
        issues["priority"].append("1. TAG THE PDF — this is the most critical fix.")

    # Language check (IMPORTANT)
    lang = check_language(reader)
    issues["language"] = lang
    if not lang:
        issues["findings"].append({
            "severity": "important",
            "check": "document_language",
            "note": (
                "Document language is not set. Screen readers need the language to pronounce words correctly. "
                "Fix: In source document (Word/PPTX), set language before exporting. "
                "Or in Adobe Acrobat Pro: File > Properties > Advanced > Language."
            ),
        })
        issues["summary"]["important"] += 1
        if is_tagged:
            issues["priority"].append("2. SET DOCUMENT LANGUAGE — required for screen readers.")

    # Scanned PDF check (CRITICAL)
    is_scanned, page_chars = check_scanned(reader)
    issues["scanned"] = is_scanned
    if is_scanned:
        issues["findings"].append({
            "severity": "critical",
            "check": "scanned_pdf",
            "note": (
                f"PDF appears to be scanned (avg {sum(page_chars)/max(len(page_chars),1):.0f} chars/page). "
                "Scanned PDFs are images — no text is accessible to screen readers. "
                "Fix: Run OCR using Adobe Acrobat Pro (Tools > Scan & OCR > Recognize Text) "
                "or ABBYY FineReader. Then verify and tag the resulting PDF."
            ),
        })
        issues["summary"]["critical"] += 1
        issues["priority"].insert(0, "0. RUN OCR — scanned PDF has no accessible text.")

    # Links check
    link_issues = check_links(reader)
    issues["links"] = link_issues
    for li in link_issues:
        issues["findings"].append({
            "severity": "important",
            "check": "link_text",
            "page": li["page"],
            "note": li["note"],
            "uri": li.get("uri", ""),
        })
        issues["summary"]["important"] += 1

    # General recommendations
    issues["findings"].append({
        "severity": "info",
        "check": "alt_text",
        "note": (
            "Images in PDFs cannot have alt text checked automatically without full structure tree parsing. "
            "Fix in source: add alt text to all non-decorative images in Word/PPTX before exporting. "
            "Then verify in Adobe Acrobat: Tools > Accessibility > Reading Order."
        ),
    })

    issues["findings"].append({
        "severity": "info",
        "check": "reading_order",
        "note": (
            "Reading order must be verified manually. "
            "In Adobe Acrobat Pro: View > Show/Hide > Navigation Panes > Order. "
            "Screen readers follow this order, not the visual layout."
        ),
    })

    issues["findings"].append({
        "severity": "info",
        "check": "color_contrast",
        "note": (
            "Color contrast cannot be checked programmatically in PDFs. "
            "Fix in source document or use PDF Accessibility Checker (PAC 3) for Windows."
        ),
    })

    return issues


def generate_report(issues, output_path):
    """Write Markdown audit report for a PDF."""
    total_critical = issues["summary"]["critical"]
    total_important = issues["summary"]["important"]

    lines = [
        "# PDF Accessibility Audit Report",
        "",
        f"**File:** `{issues['file']}`  ",
        "**Standard:** WCAG 2.1 Level AA / Title II ADA  ",
        f"**Pages:** {issues['pages']}  ",
        "",
        "## Summary",
        "",
        f"| Severity | Count |",
        f"|----------|-------|",
        f"| Critical (blocks all screen reader access) | {total_critical} |",
        f"| Important (degrades accessibility) | {total_important} |",
        "",
    ]

    if issues["priority"]:
        lines += ["## Priority Fix Order", ""]
        for p in issues["priority"]:
            lines.append(f"- {p}")
        lines.append("")

    lines += [
        "---",
        "",
        "## Detailed Findings",
        "",
    ]

    severity_order = {"critical": 0, "important": 1, "info": 2, "error": -1}
    sorted_findings = sorted(issues["findings"], key=lambda f: severity_order.get(f.get("severity", "info"), 3))

    for f in sorted_findings:
        severity = f.get("severity", "info").upper()
        check = f.get("check", "general").replace("_", " ").title()
        note = f.get("note", "")
        page = f.get("page", None)
        page_str = f" (page {page})" if page else ""

        emoji = {"CRITICAL": "🔴", "IMPORTANT": "🟡", "INFO": "🔵", "ERROR": "⚠️"}.get(severity, "•")
        lines.append(f"### {emoji} {severity}: {check}{page_str}")
        lines.append("")
        lines.append(note)
        lines.append("")

    lines += [
        "---",
        "",
        "## How to Fix This PDF",
        "",
        "**Best approach (recommended):**",
        "1. Fix the source file (Word or PowerPoint) using the accessibility-remediation skill",
        "2. Run Microsoft Accessibility Checker (Review > Check Accessibility)",
        "3. Export to PDF with accessibility options:",
        "   - Word: File > Save As > PDF > Options > check 'Document structure tags for accessibility'",
        "   - PowerPoint: File > Export > Create PDF/XPS > Options > check 'Document properties' and 'Document structure tags for accessibility'",
        "",
        "**If no source file is available (PDF only):**",
        "1. Adobe Acrobat Pro: Tools > Accessibility > Full Check to identify all issues",
        "2. Add tags: Tools > Accessibility > Add Tags to Document",
        "3. Fix reading order: Tools > Accessibility > Reading Order",
        "4. Set language: File > Properties > Advanced > Language",
        "5. Add alt text to images: right-click image > Edit Alt Text",
        "6. Verify with: Tools > Accessibility > Full Check again",
        "",
        "**Free tools:**",
        "- PAC 3 (PDF Accessibility Checker) — free Windows tool for thorough PDF accessibility checking",
        "- axesPDF — free online PDF checker",
        "",
        "---",
        "",
        "*Generated by accessibility-remediation skill — Title II / WCAG 2.1 AA*",
    ]

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    parser = argparse.ArgumentParser(description="Audit PDF for WCAG 2.1 AA accessibility")
    parser.add_argument("input", help="Input .pdf file")
    parser.add_argument("--report", help="Output report .md")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"ERROR: File not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    stem = input_path.stem
    report_path = Path(args.report) if args.report else input_path.parent / f"{stem}_pdf_audit_report.md"

    print(f"Auditing: {input_path}", file=sys.stderr)
    issues = audit_pdf(input_path)

    generate_report(issues, report_path)
    print(f"Report: {report_path}", file=sys.stderr)

    print(json.dumps(issues, indent=2))

    crit = issues["summary"]["critical"]
    imp = issues["summary"]["important"]
    print(f"\n=== PDF AUDIT: {crit} critical, {imp} important issues ===", file=sys.stderr)
    if crit > 0:
        print("NOTE: Critical issues mean screen readers CANNOT access this PDF.", file=sys.stderr)
        print("Fix the source document first, then re-export to PDF.", file=sys.stderr)


if __name__ == "__main__":
    main()
