"""Read-only local formatting lint for DOCX files."""
import argparse
import json
from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

def inherited(style, group, attribute):
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        value = getattr(getattr(style, group), attribute)
        if value is not None:
            return value
        style = style.base_style
    return None

def effective(direct, style, group, attribute):
    return direct if direct is not None else inherited(style, group, attribute)

def check(path):
    doc = Document(path)
    findings = []
    def report(where, field, actual, expected):
        if actual is None:
            state = "unknown"
        elif isinstance(expected, (int, float)):
            state = "ok" if abs(actual - expected) < 0.06 else "mismatch"
        else:
            state = "ok" if actual == expected else "mismatch"
        if state != "ok":
            findings.append(dict(location=where, field=field, actual=actual,
                                 expected=expected, state=state))
    def cm(value):
        return None if value is None else round(value.cm, 3)
    def pt(value):
        return None if value is None else round(value.pt, 3)
    for i, section in enumerate(doc.sections, 1):
        for field, expected in (("page_width", 21), ("page_height", 29.7),
                                ("left_margin", 3), ("right_margin", 2),
                                ("top_margin", 2), ("bottom_margin", 2)):
            report(f"section {i}", field, cm(getattr(section, field)), expected)
    for i, p in enumerate(doc.paragraphs, 1):
        # Body paragraphs only; titles and tables require separate review.
        if not p.text.strip() or p.style.name != "Normal":
            continue
        location = f"paragraph {i}"
        fmt = p.paragraph_format
        for field, expected in (("first_line_indent", 1.25),):
            v = effective(getattr(fmt, field), p.style, "paragraph_format", field)
            report(location, field, cm(v), expected)
        for field in ("space_before", "space_after"):
            v = effective(getattr(fmt, field), p.style, "paragraph_format", field)
            report(location, field, pt(v), 0)
        align = effective(fmt.alignment, p.style, "paragraph_format", "alignment")
        report(location, "alignment", None if align is None else str(align), str(WD_ALIGN_PARAGRAPH.JUSTIFY))
        spacing = effective(fmt.line_spacing, p.style, "paragraph_format", "line_spacing")
        spacing = spacing if type(spacing) is float else None
        report(location, "line_spacing_multiplier", spacing, 1.0)
        for j, run in enumerate(p.runs, 1):
            if not run.text.strip():
                continue
            for field, expected in (("name", "Times New Roman"), ("size", 14)):
                v = effective(getattr(run.font, field), run.style, "font", field)
                if v is None:
                    v = inherited(p.style, "font", field)
                if field == "size":
                    v = pt(v)
                report(f"{location}, run {j}", "font_" + field, v, expected)
    return findings

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    args = parser.parse_args()
    if args.file.suffix.lower() != ".docx":
        parser.error("Expected a .docx file.")
    try:
        findings = check(args.file)
    except Exception as exc:
        parser.exit(2, f"Could not inspect DOCX ({type(exc).__name__}).\n")
    print(json.dumps(findings, ensure_ascii=False, indent=2))
    return 1 if findings else 0

if __name__ == "__main__":
    raise SystemExit(main())
