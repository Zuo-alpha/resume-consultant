#!/usr/bin/env python3
"""Convert a public-facing resume Markdown draft into a formatted DOCX.

This helper contains no candidate data. Author/title/photo come from an
external config file or CLI options; blockquote metadata before the first
level-2 heading is internal and is not exported. After that heading, a
"> " blockquote is a normal content paragraph (used for longer project
descriptions); a bare ">" line is a spacer.

Requires: python-docx (tested with 1.2.0).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

try:
    from docx import Document
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError as exc:  # pragma: no cover - depends on the host environment
    raise SystemExit(
        "md_to_docx.py requires python-docx. Run it with a Python environment "
        "that already provides it, or install it with pip. "
        f"Import error: {exc}"
    ) from exc


PRESETS: dict[str, dict[str, Any]] = {
    "standard": {
        "body_font": "宋体",
        "heading_font": "微软雅黑",
        "body_pt": 10.0,
        "h1_pt": 19.0,
        "intent_pt": 10.5,
        "h2_pt": 11.6,
        "h3_pt": 10.4,
        "h4_pt": 10.1,
        "accent": "1F4E79",
        "dark": "262A30",
        "margin_top": 1.5,
        "margin_bottom": 1.5,
        "margin_left": 1.8,
        "margin_right": 1.8,
        "line_spacing": 1.2,
        "h2_before": 9.0,
        "h2_after": 3.0,
        "h3_before": 6.0,
        "h3_after": 2.0,
        "h4_before": 5.0,
        "h4_after": 2.0,
        "bullet_after": 2.0,
        "body_after": 1.5,
    },
    "compact": {
        "body_font": "宋体",
        "heading_font": "微软雅黑",
        "body_pt": 9.65,
        "h1_pt": 18.5,
        "intent_pt": 10.2,
        "h2_pt": 11.6,
        "h3_pt": 10.3,
        "h4_pt": 10.1,
        "accent": "1F4E79",
        "dark": "262A30",
        "margin_top": 1.15,
        "margin_bottom": 1.05,
        "margin_left": 1.5,
        "margin_right": 1.5,
        "line_spacing": 1.05,
        "h2_before": 7.0,
        "h2_after": 2.0,
        "h3_before": 5.0,
        "h3_after": 1.0,
        "h4_before": 5.0,
        "h4_after": 2.0,
        "bullet_after": 1.5,
        "body_after": 1.0,
    },
}

CONFIG_KEYS = {
    "profile",
    "author",
    "last_modified_by",
    "title",
    "subject",
    "photo",
    "photo_width_cm",
    "force",
}


def _set_rfonts(rpr: Any, font_name: str) -> None:
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attribute in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attribute), font_name)


def _add_run(
    paragraph: Any,
    text: str,
    font_name: str,
    size_pt: float,
    *,
    bold: bool | None = False,
    color: str | None = None,
) -> Any:
    run = paragraph.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    _set_rfonts(run._element.get_or_add_rPr(), font_name)
    return run


def _add_rich_text(
    paragraph: Any,
    text: str,
    font_name: str,
    size_pt: float,
    color: str,
) -> None:
    for part in re.split(r"(\*\*.*?\*\*)", text):
        if not part:
            continue
        if len(part) >= 4 and part.startswith("**") and part.endswith("**"):
            _add_run(paragraph, part[2:-2], font_name, size_pt, bold=True, color=color)
        else:
            _add_run(paragraph, part, font_name, size_pt, bold=False, color=color)


def _heading_text(text: str) -> str:
    return text.replace("**", "").strip()


def _no_table_borders(table: Any) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement("w:" + edge)
        element.set(qn("w:val"), "nil")
        borders.append(element)
    tbl_pr.append(borders)


def _bottom_border(paragraph: Any, color: str) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    p_pr.append(borders)


def _format_paragraph(
    paragraph: Any,
    style: dict[str, Any],
    *,
    before: float = 0.0,
    after: float = 0.0,
    keep_next: bool = False,
    left_cm: float | None = None,
    first_cm: float | None = None,
) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = style["line_spacing"]
    fmt.keep_with_next = keep_next
    if left_cm is not None:
        fmt.left_indent = Cm(left_cm)
    if first_cm is not None:
        fmt.first_line_indent = Cm(first_cm)


def _render_header_line(
    paragraph: Any,
    line: str,
    style: dict[str, Any],
    *,
    first_line: bool,
) -> None:
    if line.startswith("# "):
        _add_run(
            paragraph,
            _heading_text(line[2:]),
            style["heading_font"],
            style["h1_pt"],
            bold=True,
            color=style["accent"],
        )
        _format_paragraph(paragraph, style, after=1.0)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif line.startswith("**求职意向"):
        _add_run(
            paragraph,
            _heading_text(line),
            style["heading_font"],
            style["intent_pt"],
            bold=True,
            color=style["accent"],
        )
        _format_paragraph(paragraph, style, before=1.0 if first_line else 0.0, after=2.0)
    else:
        _add_rich_text(
            paragraph,
            line,
            style["body_font"],
            style["body_pt"],
            style["dark"],
        )
        _format_paragraph(paragraph, style, after=0.0)


def _validate_markdown(lines: list[str]) -> None:
    if not any(line.startswith("## ") for line in lines):
        raise ValueError("input has no level-2 section heading ('## ...')")
    in_fence = False
    for number, raw in enumerate(lines, 1):
        stripped = raw.strip()
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_fence = not in_fence
            raise ValueError(f"line {number}: code fences are not supported in resume source")
        if re.match(r"^\|?\s*:?-{3,}", stripped) and "|" in stripped:
            raise ValueError(f"line {number}: Markdown tables are not supported in resume body")
        if stripped.startswith("|") and stripped.endswith("|"):
            raise ValueError(f"line {number}: Markdown tables are not supported in resume body")
        if re.match(r"^!\[[^\]]*\]\(", stripped):
            raise ValueError(f"line {number}: use --photo for an optional header photo")


def _load_config(path: Path | None) -> dict[str, Any]:
    if path is None:
        return {}
    raw = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(raw, dict):
        raise ValueError("config must be a JSON object")
    unknown = sorted(key for key in raw if not key.startswith("_") and key not in CONFIG_KEYS)
    if unknown:
        raise ValueError("unknown config key(s): " + ", ".join(unknown))
    return {key: value for key, value in raw.items() if not key.startswith("_")}


def _metadata_value(value: Any) -> str:
    if value is None:
        return ""
    if not isinstance(value, str):
        raise ValueError("metadata values must be strings")
    if value.startswith("<") and value.endswith(">"):
        raise ValueError("metadata still contains a template placeholder")
    return value


def _set_metadata(doc: Any, author: str, modifier: str, title: str, subject: str) -> None:
    now = datetime.now(timezone.utc).replace(microsecond=0)
    props = doc.core_properties
    props.author = author
    props.last_modified_by = modifier
    props.title = title
    props.subject = subject
    props.comments = ""
    props.keywords = ""
    props.category = ""
    props.content_status = ""
    props.identifier = ""
    props.version = ""
    props.language = "zh-CN"
    props.revision = 1
    props.created = now
    props.modified = now


def _scrub_generator_properties(path: Path) -> None:
    """Remove python-docx's stock Application value without touching content."""
    temporary = path.with_name(path.name + ".tmp")
    try:
        with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(
            temporary, "w", zipfile.ZIP_DEFLATED
        ) as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == "docProps/app.xml":
                    text = data.decode("utf-8")
                    text = re.sub(
                        r"<Application>.*?</Application>",
                        "<Application>resume-consultant</Application>",
                        text,
                    )
                    data = text.encode("utf-8")
                target.writestr(item, data)
        os.replace(temporary, path)
    finally:
        if temporary.exists():
            temporary.unlink()


def build(
    source: Path,
    output: Path,
    style: dict[str, Any],
    *,
    author: str,
    modifier: str,
    title: str | None,
    subject: str | None,
    photo: Path | None,
    photo_width_cm: float,
    force: bool,
) -> dict[str, Any]:
    if output.suffix.lower() != ".docx":
        raise ValueError("output must end with .docx")
    if output.exists() and not force:
        raise FileExistsError(f"output already exists (use --force for a rebuildable derived file): {output}")

    lines = source.read_text(encoding="utf-8-sig").splitlines()
    _validate_markdown(lines)
    first_section = next(i for i, line in enumerate(lines) if line.startswith("## "))
    header_lines = [
        line.strip()
        for line in lines[:first_section]
        if line.strip() and not line.lstrip().startswith(">")
    ]
    if not header_lines:
        raise ValueError("no exportable header lines before the first level-2 heading")

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(style["margin_top"])
    section.bottom_margin = Cm(style["margin_bottom"])
    section.left_margin = Cm(style["margin_left"])
    section.right_margin = Cm(style["margin_right"])

    normal = doc.styles["Normal"]
    normal.font.name = style["body_font"]
    normal.font.size = Pt(style["body_pt"])
    _set_rfonts(normal.element.get_or_add_rPr(), style["body_font"])
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = style["line_spacing"]

    if photo is not None:
        if not photo.is_file():
            raise FileNotFoundError(f"photo not found: {photo}")
        usable_width = 21.0 - float(style["margin_left"]) - float(style["margin_right"])
        photo_col = max(float(photo_width_cm) + 0.45, 2.7)
        if photo_col >= usable_width - 7.0:
            raise ValueError("photo column leaves too little room for header text")
        table = doc.add_table(rows=1, cols=2)
        table.autofit = False
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        _no_table_borders(table)
        left, right = table.rows[0].cells
        left_col = usable_width - photo_col
        table.columns[0].width = Cm(left_col)
        table.columns[1].width = Cm(photo_col)
        left.width = Cm(left_col)
        right.width = Cm(photo_col)
        left.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        right.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for index, line in enumerate(header_lines):
            paragraph = left.paragraphs[0] if index == 0 else left.add_paragraph()
            _render_header_line(paragraph, line, style, first_line=index == 0)
        paragraph = right.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.add_run().add_picture(str(photo), width=Cm(float(photo_width_cm)))
    else:
        for index, line in enumerate(header_lines):
            paragraph = doc.add_paragraph()
            _render_header_line(paragraph, line, style, first_line=index == 0)

    first_h1 = next((line[2:].strip() for line in header_lines if line.startswith("# ")), "")
    resolved_title = title if title else re.sub(r"\s*[｜|]\s*", "-", _heading_text(first_h1))
    resolved_subject = subject if subject else resolved_title

    for raw in lines[first_section:]:
        line = raw.rstrip()
        stripped = line.strip()
        if not stripped:
            continue
        # Blockquote metadata before the first "## " (the document header) was
        # removed above. After the first "## ", "> " is normal body content;
        # the existing resume source uses it for longer project descriptions.
        if stripped == ">":
            continue
        if stripped.startswith(">"):
            paragraph = doc.add_paragraph()
            _add_rich_text(paragraph, stripped[1:].strip(), style["body_font"], style["body_pt"], style["dark"])
            _format_paragraph(paragraph, style, after=style["body_after"], left_cm=0.15)
        elif line.startswith("## "):
            paragraph = doc.add_paragraph()
            _add_run(
                paragraph,
                _heading_text(line[3:]),
                style["heading_font"],
                style["h2_pt"],
                bold=True,
                color=style["accent"],
            )
            _format_paragraph(
                paragraph,
                style,
                before=style["h2_before"],
                after=style["h2_after"],
                keep_next=True,
            )
            _bottom_border(paragraph, style["accent"])
        elif line.startswith("### "):
            paragraph = doc.add_paragraph()
            _add_run(
                paragraph,
                _heading_text(line[4:]),
                style["heading_font"],
                style["h3_pt"],
                bold=True,
                color=style["accent"],
            )
            _format_paragraph(
                paragraph,
                style,
                before=style["h3_before"],
                after=style["h3_after"],
                keep_next=True,
            )
        elif line.startswith("#### "):
            paragraph = doc.add_paragraph()
            _add_run(
                paragraph,
                _heading_text(line[5:]),
                style["heading_font"],
                style["h4_pt"],
                bold=True,
                color=style["dark"],
            )
            _format_paragraph(
                paragraph,
                style,
                before=style["h4_before"],
                after=style["h4_after"],
                keep_next=True,
            )
        elif stripped.startswith("- "):
            paragraph = doc.add_paragraph()
            _add_run(
                paragraph,
                "• ",
                style["body_font"],
                style["body_pt"],
                bold=False,
                color=style["accent"],
            )
            _add_rich_text(paragraph, stripped[2:].strip(), style["body_font"], style["body_pt"], style["dark"])
            _format_paragraph(
                paragraph,
                style,
                after=style["bullet_after"],
                left_cm=0.48,
                first_cm=-0.38,
            )
        else:
            paragraph = doc.add_paragraph()
            _add_rich_text(paragraph, stripped, style["body_font"], style["body_pt"], style["dark"])
            _format_paragraph(paragraph, style, after=style["body_after"])

    _set_metadata(doc, author, modifier, resolved_title, resolved_subject)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))
    _scrub_generator_properties(output)
    return {
        "ok": True,
        "output": str(output),
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "images": len(doc.inline_shapes),
    }


def _parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, type=Path, help="UTF-8 public-facing Markdown")
    parser.add_argument("--output", required=True, type=Path, help="destination .docx")
    parser.add_argument("--config", type=Path, help="external JSON config; keep personal values here")
    parser.add_argument("--profile", choices=sorted(PRESETS), help="layout preset")
    parser.add_argument("--author", help="DOCX author metadata; prefer config")
    parser.add_argument("--title", help="DOCX title metadata; derived from H1 when omitted")
    parser.add_argument("--subject", help="DOCX subject metadata")
    parser.add_argument("--photo", type=Path, help="optional approved header photo")
    parser.add_argument("--photo-width-cm", type=float, help="photo width in cm (default 2.55)")
    parser.add_argument("--force", action="store_true", help="replace an existing derived output")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = _parse_args(argv)
    try:
        config = _load_config(args.config)
        profile = args.profile or config.get("profile") or "standard"
        if profile not in PRESETS:
            raise ValueError("profile must be one of: " + ", ".join(sorted(PRESETS)))
        style = PRESETS[profile]

        raw_photo = args.photo if args.photo is not None else config.get("photo")
        photo: Path | None = None
        if raw_photo not in (None, ""):
            photo = Path(raw_photo)
            if not photo.is_absolute() and args.photo is None and args.config is not None:
                photo = (args.config.parent / photo).resolve()

        width = args.photo_width_cm
        if width is None:
            width = float(config.get("photo_width_cm", 2.55))
        if not (0 < width < 6):
            raise ValueError("photo width must be between 0 and 6 cm")

        author = _metadata_value(args.author if args.author is not None else config.get("author", ""))
        modifier = _metadata_value(
            config.get("last_modified_by", author) if args.author is None else author
        )
        title = _metadata_value(args.title if args.title is not None else config.get("title"))
        subject = _metadata_value(args.subject if args.subject is not None else config.get("subject"))
        force = bool(args.force or config.get("force", False))
        result = build(
            args.input,
            args.output,
            style,
            author=author,
            modifier=modifier or author,
            title=title,
            subject=subject,
            photo=photo,
            photo_width_cm=width,
            force=force,
        )
        print(json.dumps(result, ensure_ascii=True))
        return 0
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
