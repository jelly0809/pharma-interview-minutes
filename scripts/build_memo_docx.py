"""Build a formatted interview memo DOCX from structured JSON."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = SKILL_ROOT / "assets" / "会议纪要模板.docx"
FONT = "华文楷体"
TITLE_BLUE = RGBColor(0x2F, 0x54, 0x96)

FORBIDDEN_MEMO_PHRASES = (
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
    "待核实",
    "待确认",
    "需核实",
    "需核对",
    "尚未确认",
    "未确认",
)


def set_east_asia(run, font: str = FONT) -> None:
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.get_or_add_rFonts()
    fonts.set(qn("w:eastAsia"), font)


def add_run(
    paragraph,
    text: str,
    *,
    bold: bool = False,
    size: float = 10.5,
    color: RGBColor | None = None,
):
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    set_east_asia(run)
    if color is not None:
        run.font.color.rgb = color
    return run


def clear_body(doc: Document) -> None:
    body = doc._body._element
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def set_update_fields(doc: Document) -> None:
    settings = doc.settings._element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")


def set_hanging_indent(paragraph, left_twips: int, hanging_twips: int = 245) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:left"), str(left_twips))
    ind.set(qn("w:hanging"), str(hanging_twips))


def add_part_title(doc: Document, text: str, *, page_break: bool) -> None:
    paragraph = doc.add_paragraph(style="Heading 2")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(8)
    paragraph.paragraph_format.line_spacing = 1.25
    paragraph.paragraph_format.keep_with_next = True
    paragraph.paragraph_format.page_break_before = page_break
    add_run(paragraph, text, bold=True, color=TITLE_BLUE)


def add_metadata(doc: Document, text: str, *, after_pt: float) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(after_pt)
    paragraph.paragraph_format.line_spacing = 1.25
    add_run(paragraph, text)


def add_heading(doc: Document, text: str, level: int) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.space_before = Pt(10 if level == 1 else 6)
    paragraph.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    paragraph.paragraph_format.line_spacing = 1.25
    paragraph.paragraph_format.keep_with_next = True
    add_run(paragraph, text, bold=True)


def add_bullet(
    doc: Document,
    *,
    lead: str,
    text: str,
    level: int,
) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.line_spacing = 1.25
    set_hanging_indent(paragraph, 346 if level == 1 else 700)
    add_run(paragraph, "•  ")
    if lead:
        add_run(paragraph, lead, bold=True)
        if text:
            add_run(paragraph, "：" + text)
    elif text:
        add_run(paragraph, text)


def add_paragraph_text(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.line_spacing = 1.25
    add_run(paragraph, text)


def add_transcript_entry(doc: Document, speaker: str, text: str) -> None:
    label = doc.add_paragraph()
    label.paragraph_format.space_before = Pt(0)
    label.paragraph_format.space_after = Pt(0)
    label.paragraph_format.line_spacing = 1.3208333333333333
    label.paragraph_format.keep_with_next = True
    add_run(label, speaker, bold=True)

    body = doc.add_paragraph()
    body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body.paragraph_format.space_before = Pt(0)
    body.paragraph_format.space_after = Pt(0)
    body.paragraph_format.line_spacing = 1.3208333333333333
    add_run(body, text)


def iter_memo_text(payload: dict) -> list[str]:
    values = [payload.get("memo_title", "")] + list(payload.get("metadata", []))
    for block in payload.get("memo", []):
        for key in ("text", "lead"):
            if block.get(key):
                values.append(str(block[key]))
    return values


def validate_payload(payload: dict) -> None:
    if not payload.get("memo_title"):
        raise ValueError("content JSON must include memo_title")
    if not payload.get("transcript_title"):
        raise ValueError("content JSON must include transcript_title")
    if not isinstance(payload.get("memo"), list) or not payload["memo"]:
        raise ValueError("content JSON must include a non-empty memo list")
    if not isinstance(payload.get("transcript"), list) or not payload["transcript"]:
        raise ValueError("content JSON must include a non-empty transcript list")

    allowed_types = {"section", "subsection", "bullet", "paragraph"}
    for index, block in enumerate(payload["memo"], start=1):
        block_type = block.get("type")
        if block_type not in allowed_types:
            raise ValueError(f"memo block {index} has unsupported type: {block_type}")
        if block_type in {"section", "subsection", "paragraph"} and not block.get("text"):
            raise ValueError(f"memo block {index} requires text")
        if block_type == "bullet" and not any(block.get(key) for key in ("lead", "text")):
            raise ValueError(f"memo block {index} requires lead or text")

    memo_text = "\n".join(iter_memo_text(payload))
    hits = [phrase for phrase in FORBIDDEN_MEMO_PHRASES if phrase in memo_text]
    if hits:
        raise ValueError(
            "memo content contains forbidden role-attribution or verification phrases: "
            + ", ".join(hits)
        )


def build(payload: dict, template: Path, output: Path) -> None:
    validate_payload(payload)
    doc = Document(template)
    clear_body(doc)

    add_part_title(doc, str(payload["memo_title"]), page_break=False)
    metadata = payload.get("metadata", [])
    for index, line in enumerate(metadata):
        after = 6 if index == len(metadata) - 1 else 2
        add_metadata(doc, str(line), after_pt=after)

    for block in payload["memo"]:
        block_type = block["type"]
        if block_type == "section":
            add_heading(doc, str(block["text"]), 1)
        elif block_type == "subsection":
            add_heading(doc, str(block["text"]), 2)
        elif block_type == "bullet":
            level = int(block.get("level", 1))
            if level not in {1, 2}:
                raise ValueError("bullet level must be 1 or 2")
            add_bullet(
                doc,
                lead=str(block.get("lead", "")),
                text=str(block.get("text", "")),
                level=level,
            )
        elif block_type == "paragraph":
            add_paragraph_text(doc, str(block["text"]))

    add_part_title(doc, str(payload["transcript_title"]), page_break=True)
    for index, entry in enumerate(payload["transcript"], start=1):
        if not entry.get("speaker") or entry.get("text") is None:
            raise ValueError(f"transcript entry {index} requires speaker and text")
        add_transcript_entry(doc, str(entry["speaker"]), str(entry["text"]))

    set_update_fields(doc)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--content", required=True, type=Path, help="UTF-8 JSON content file")
    parser.add_argument("--output", required=True, type=Path, help="Final DOCX path")
    parser.add_argument(
        "--template",
        type=Path,
        default=DEFAULT_TEMPLATE,
        help="Reference DOCX used for page setup, footer and styles",
    )
    args = parser.parse_args()

    payload = json.loads(args.content.read_text(encoding="utf-8-sig"))
    build(payload, args.template, args.output)
    print(args.output.resolve())


if __name__ == "__main__":
    main()
