---
name: accessibility-remediation
description: "Use this skill when the user wants to check, audit, fix, or remediate documents for accessibility compliance under Title II of the ADA, WCAG 2.1 Level AA, or Section 508. Triggers include: 'make accessible', 'accessibility check', 'remediate for accessibility', 'ADA compliance', 'WCAG', 'Title II', 'screen reader', or requests to audit .pptx/.docx/.pdf files for accessibility issues. Also trigger when the user wants to create accessible course materials, update documents for disability compliance, or prepare content for students with disabilities."
---

# Accessibility Remediation Skill

Audit and fix course materials (PPTX, DOCX, PDF) for compliance with **Title II of the ADA / WCAG 2.1 Level AA**.

SBU and other public universities must comply by **April 24, 2026**.

---

## Quick Reference

| File Type | Script | Output |
|-----------|--------|--------|
| `.pptx` | `python scripts/audit_pptx.py <file>` | `*_accessible.pptx` + `*_audit_report.md` |
| `.docx` | `python scripts/audit_docx.py <file>` | `*_accessible.docx` + `*_audit_report.md` |
| `.pdf` | `python scripts/audit_pdf.py <file>` | `*_pdf_audit_report.md` (fix source, re-export) |

---

## Workflow

### Step 1: Run the Audit Script

```bash
# PPTX
python scripts/audit_pptx.py "path/to/file.pptx"

# DOCX
python scripts/audit_docx.py "path/to/file.docx"

# PDF
python scripts/audit_pdf.py "path/to/file.pdf"
```

The script outputs a JSON summary of issues to stdout. Read it carefully.

### Step 2: Auto-Fix Eligible Issues

The audit scripts can auto-fix certain issues and save a remediated file. Issues are classified:

| Category | Auto-Fixed | Requires Human Review |
|----------|-----------|----------------------|
| Images missing alt text | Yes — Claude generates descriptive alt text | Complex diagrams may need long descriptions |
| Tables missing header row | Yes — marks first row as header | Merged/split cells must be manually restructured |
| Document language not set | Yes — sets to `en-US` | Verify if content is in another language |
| Generic link text ("click here", raw URLs) | Flagged with suggestion | Human must choose appropriate link text |
| Heading hierarchy violations | Flagged with specific fix | Human confirms correct structure |
| Color contrast | Reported only — tool cannot change colors | Must be fixed in the authoring tool |
| Missing captions/transcripts | Reported only | Must be added in the video platform |

### Step 3: For Each Image Without Alt Text

When the script flags an image, **you must generate appropriate alt text**:
- Describe content and function clearly
- Keep to 125–150 characters
- Use complete sentences
- No "Image of" or "Picture of" prefix
- If image is purely decorative (adds no information), mark as decorative

Then add alt text using the script's `--add-alt` mode or directly via XML editing (see format-specific guides below).

### Step 4: For Issues Requiring Human Review

Add **tracked changes or comments** to the document flagging each issue so the instructor knows what to fix:
- Color contrast: note the specific element and required 4.5:1 ratio
- Merged cells: note which table and suggest restructuring
- Missing captions: note which video and point to Echo 360

### Step 5: Deliver

Provide:
1. The remediated file (`*_accessible.pptx/docx`)
2. The audit report (`*_audit_report.md`)
3. A brief summary: what was fixed, what still needs attention, priority order

---

## WCAG 2.1 Level AA Requirements Checklist

### 1. Headings (WCAG 1.3.1, 2.4.6)
- [ ] One H1 per document/page — the main title
- [ ] Hierarchy is logical: H1 → H2 → H3, never skip levels
- [ ] Headings are descriptive (not "Introduction", "Details", "Section 2")
- [ ] Images cannot serve as H1 — must include text

### 2. Images & Alt Text (WCAG 1.1.1)
- [ ] Every non-decorative image has alt text
- [ ] Alt text is 125–150 characters, descriptive, no "Image of" prefix
- [ ] Decorative images are marked as decorative (empty alt `""`)
- [ ] Complex images (STEM diagrams, charts) have a long description in body text or caption

### 3. Tables (WCAG 1.3.1)
- [ ] All tables have a header row with column labels
- [ ] No merged or split cells (confuses screen readers)
- [ ] Rows do not break across pages
- [ ] No tables used for layout purposes

### 4. Links (WCAG 2.4.4)
- [ ] Link text describes the destination (not "click here", "read more", "link")
- [ ] No raw URLs as link text
- [ ] Links that open in a new tab say "(opens in new tab)" in the link text
- [ ] Link text differs from surrounding text by more than color (also bold/underlined)

### 5. Color & Contrast (WCAG 1.4.3, 1.4.1)
- [ ] Text-to-background contrast ratio ≥ 4.5:1 for normal text
- [ ] Text-to-background contrast ratio ≥ 3:1 for large text (18pt+)
- [ ] Information is NOT conveyed by color alone (also use text, icons, patterns)
- [ ] Caption/alt text contrast meets minimum ratio

### 6. Multimedia (WCAG 1.2.2, 1.2.3, 2.2.2)
- [ ] All videos have closed captions (≥98% accuracy)
- [ ] All videos have transcripts (in addition to captions)
- [ ] Videos do NOT autoplay when page loads
- [ ] No blinking or flashing content (can cause seizures)
- [ ] User can control the media player

### 7. Document Language (WCAG 3.1.1)
- [ ] Document language is set (e.g., English → `en-US`)

### 8. Reading Order (WCAG 1.3.2)
- [ ] Content reads in a logical order for screen readers
- [ ] In PPTX: tab order of shapes matches visual reading order
- [ ] Avoid text boxes floating over images without logical placement

---

## Format-Specific Notes

### PPTX
- Use `python-pptx` for alt text, table headers, language
- Alt text lives in shape XML: `<p:nvPr><p:cNvPr descr="alt text here"/>`
- Table header: set `<a:tableStyleId>` and first-row header property
- Check tab order: slide XML lists shapes in reading order

### DOCX
- Use `python-docx` + XML unpacking for detailed fixes
- Alt text: `<wp:docPr descr="alt text"/>` inside `<w:drawing>`
- Table header rows: `<w:tblHeader/>` in first row's `<w:trPr>`
- Heading levels: `<w:pStyle w:val="Heading1"/>` etc.
- Language: `<w:lang w:val="en-US"/>` in `<w:rPr>` and document defaults

### PDF
- PDFs cannot be reliably fixed without the source file
- If a PDF was exported from Word or PowerPoint, fix the source first, then re-export
- For scanned PDFs: use OCR (Adobe Acrobat or ABBYY) to create a tagged PDF
- Key checks: tagged PDF (`/MarkInfo`), language (`/Lang`), reading order

---

## Dependencies

```bash
pip install python-pptx python-docx pypdf pdfminer.six
```
