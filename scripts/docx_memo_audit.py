"""Audit a formatted pharma interview memo DOCX.

The checks cover structure, visible wording, source-token retention and the
recurring Word formatting rules. They do not prove semantic completeness or
visual pagination correctness; those still require source review and opening
the final DOCX in Word.
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


FORBIDDEN = (
    "受访者称",
    "受访者表示",
    "受访者认为",
    "专家指出",
    "专家认为",
    "专家表示",
    "专家称",
    "据专家介绍",
    "项目组认为",
    "交流口径称",
    "会议口径称",
    "访谈中",
    "本次访谈",
    "材料估计",
    "材料给出",
    "交流中称",
    "交流显示",
    "会上推测",
    "会上称",
    "会上有人",
    "交流表明",
    "本次会议表明",
    "参会人员认为",
    "根据会议内容",
    "待核实",
    "待确认",
    "需核实",
    "需核对",
    "尚未确认",
    "未确认",
)
TOKEN_RE = re.compile(r"[A-Za-z][A-Za-z0-9+./-]*|[+-]?\d[\d,]*(?:\.\d+)?%?")
SECTION_RE = re.compile(r"^\d+[.、]\s*")
SUBSECTION_RE = re.compile(r"^\d+\.\d+\s*")
BULLET_RE = re.compile(r"^[•·]\s*")
TITLE_BLUE = "2F5496"
VAGUE_PHRASES = (
    "重要背景",
    "共同拉动",
    "共同驱动",
    "明显差异",
    "相对稳健",
    "重要来源",
    "重要承接端",
    "持续推进",
    "阶段性转移",
    "值得关注",
    "面临挑战",
)


def load_doc(path: Path):
    doc = Document(path)
    paragraphs = [Paragraph(p, doc) for p in doc.element.body.iter(qn("w:p"))]
    return doc, paragraphs, "\n".join(p.text for p in paragraphs)


def effective_style_value(paragraph, attr):
    seen = set()
    style = paragraph.style
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        value = getattr(style.font, attr)
        if value is not None:
            return value
        style = style.base_style
    return None


def effective_run_value(run, paragraph, attr):
    value = getattr(run.font, attr)
    if value is not None:
        return value
    return effective_style_value(paragraph, attr)


def effective_color(run, paragraph):
    if run.font.color.rgb is not None:
        return str(run.font.color.rgb)
    return effective_style_value(paragraph, "color").rgb if effective_style_value(paragraph, "color") else None


def east_asia_font(run):
    rpr = run._element.rPr
    if rpr is None:
        return None
    fonts = rpr.rFonts
    return fonts.get(qn("w:eastAsia")) if fonts is not None else None


def format_issues(doc, paragraphs, part_titles):
    issues = []
    warnings = []
    section = doc.sections[0] if doc.sections else None
    geometry = {}
    if section is None:
        issues.append("Document has no section")
        return issues, warnings, geometry

    width_in = section.page_width.inches
    height_in = section.page_height.inches
    geometry = {
        "page_inches": [round(width_in, 2), round(height_in, 2)],
        "margins_inches": [
            round(section.left_margin.inches, 2),
            round(section.right_margin.inches, 2),
            round(section.top_margin.inches, 2),
            round(section.bottom_margin.inches, 2),
        ],
    }
    if abs(width_in - 8.27) > 0.04 or abs(height_in - 11.69) > 0.04:
        issues.append("Page size differs from A4 portrait reference")
    expected_margins = [0.75, 0.75, 2.07, 1.0]
    if any(abs(actual - expected) > 0.04 for actual, expected in zip(geometry["margins_inches"], expected_margins)):
        issues.append("Page margins differ from reference: expected L/R 0.75, T 2.07, B 1.00 inches")

    if len(part_titles) < 2:
        issues.append("Expected two Heading 2 part titles: 访谈纪要 and 逐字稿")
        return issues, warnings, geometry

    memo_title, transcript_title = part_titles[0], part_titles[1]
    if memo_title._element.getparent().index(memo_title._element) >= transcript_title._element.getparent().index(transcript_title._element):
        issues.append("访谈纪要 title must appear before 逐字稿 title")
    if not transcript_title.paragraph_format.page_break_before:
        issues.append("逐字稿 title must use page_break_before")

    for label, paragraph in (("访谈纪要", memo_title), ("逐字稿", transcript_title)):
        text_run = next((run for run in paragraph.runs if run.text.strip()), None)
        if text_run is None:
            issues.append(f"{label} title has no text run")
            continue
        size = effective_run_value(text_run, paragraph, "size")
        color = effective_color(text_run, paragraph)
        if size is None or abs(size.pt - 10.5) > 0.1:
            issues.append(f"{label} title font size is not 10.5 pt")
        if effective_run_value(text_run, paragraph, "bold") is not True:
            issues.append(f"{label} title is not bold")
        if color != TITLE_BLUE:
            issues.append(f"{label} title color is not #{TITLE_BLUE}")
        if east_asia_font(text_run) != "华文楷体":
            warnings.append(f"{label} title East Asian font is not explicitly 华文楷体")

    for paragraph in paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        if SECTION_RE.match(text) or SUBSECTION_RE.match(text):
            if paragraph.paragraph_format.line_spacing is not None and abs(paragraph.paragraph_format.line_spacing - 1.25) > 0.02:
                issues.append(f"Heading line spacing differs from 1.25: {text[:60]}")
        if BULLET_RE.match(text):
            if not any(run.bold and run.text.strip() for run in paragraph.runs):
                warnings.append(f"Bullet has no bold conclusion lead: {text[:80]}")

    return issues, warnings, geometry


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--docx", required=True)
    parser.add_argument("--source")
    parser.add_argument("--transcript")
    parser.add_argument("--required-term", action="append", default=[])
    parser.add_argument(
        "--allow-missing-token",
        action="append",
        default=[],
        help="Exact source token intentionally changed; record its reason separately.",
    )
    parser.add_argument("--strict", action="store_true", help="Promote warnings to failures.")
    args = parser.parse_args()

    path = Path(args.docx)
    issues, warnings = [], []
    try:
        with zipfile.ZipFile(path) as archive:
            bad_part = archive.testzip()
            if bad_part:
                raise ValueError(f"Corrupt ZIP part: {bad_part}")
        doc, paragraphs, text = load_doc(path)
        source_text = load_doc(Path(args.source))[2] if args.source else None
        transcript_text = (
            Path(args.transcript).read_text(encoding="utf-8-sig")
            if args.transcript
            else None
        )
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
        print(
            json.dumps(
                {"file": str(path.resolve()), "pass": False, "issues": [str(exc)]},
                ensure_ascii=False,
                indent=2,
            )
        )
        return 1

    if not text.strip():
        issues.append("Document body is empty")

    transcript_heading = next(
        (
            index
            for index, paragraph in enumerate(paragraphs)
            if paragraph.style.name.startswith("Heading") and "逐字稿" in paragraph.text
        ),
        len(paragraphs),
    )
    memo_text = "\n".join(paragraph.text for paragraph in paragraphs[:transcript_heading])

    forbidden_hits = {
        phrase: memo_text.count(phrase) for phrase in FORBIDDEN if phrase in memo_text
    }
    if forbidden_hits:
        issues.append("Forbidden role-attribution or verification phrases found")

    vague_hits = {
        phrase: memo_text.count(phrase) for phrase in VAGUE_PHRASES if phrase in memo_text
    }
    if vague_hits:
        warnings.append("Vague analyst phrases found; replace with concrete facts or scope")

    part_titles = [
        paragraph
        for paragraph in paragraphs
        if paragraph.style.name.startswith("Heading")
        and any(label in paragraph.text for label in ("访谈纪要", "逐字稿"))
    ]
    format_findings, format_warnings, geometry = format_issues(doc, paragraphs, part_titles)
    issues.extend(format_findings)
    warnings.extend(format_warnings)

    numbered_titles = [
        paragraph.text.strip()
        for paragraph in paragraphs
        if SECTION_RE.match(paragraph.text.strip())
        or SUBSECTION_RE.match(paragraph.text.strip())
    ]
    for title in numbered_titles:
        bare = SECTION_RE.sub("", SUBSECTION_RE.sub("", title)).strip()
        if len(bare) < 8:
            warnings.append(f"Review potentially generic heading: {title}")

    missing_tokens = []
    allowed = set(args.allow_missing_token)
    if source_text is not None:
        missing_tokens = sorted(
            set(TOKEN_RE.findall(source_text))
            - set(TOKEN_RE.findall(text))
            - allowed
        )
        if missing_tokens:
            issues.append("Numeric/Latin tokens disappeared from source; review required")

    required_missing = [term for term in args.required_term if term not in text]
    if required_missing:
        issues.append("Required terms are missing")

    transcript_terms_missing = []
    if transcript_text is not None:
        candidates = set(re.findall(r"[A-Za-z][A-Za-z0-9+./-]{2,}", transcript_text))
        important = {
            token
            for token in candidates
            if any(character.isupper() for character in token) or len(token) >= 5
        }
        transcript_terms_missing = sorted(token for token in important if token not in text)
        if transcript_terms_missing:
            warnings.append("Transcript term candidates need contextual review")

    if args.strict and warnings:
        issues.extend(f"Strict warning: {warning}" for warning in warnings)

    report = {
        "file": str(path.resolve()),
        "paragraphs_including_tables": len(paragraphs),
        "characters": len(text),
        "geometry": geometry,
        "part_titles": [paragraph.text for paragraph in part_titles],
        "numbered_heading_candidates": numbered_titles,
        "forbidden_hits": forbidden_hits,
        "vague_phrase_hits": vague_hits,
        "missing_source_tokens": missing_tokens,
        "allowed_missing_tokens": sorted(allowed),
        "missing_required_terms": required_missing,
        "transcript_terms_not_in_docx_sample": transcript_terms_missing[:100],
        "issues": issues,
        "warnings": sorted(set(warnings)),
        "pass": not issues,
        "scope": (
            "Enabled machine checks only; manually verify completeness, hierarchy, "
            "insight quality, facts and the final DOCX in Word."
        ),
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["pass"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
