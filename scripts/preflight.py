#!/usr/bin/env python3
"""Read-only release preflight for a resume DOCX and its rendered PDF.

The report contains check codes, counts and dimensions only; it never echoes
resume text or configured private metadata. Exit 0 means no FAIL check.

Requires: python-docx and (when --pdf is given) pypdf.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Iterable

try:
    from docx import Document
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "preflight.py requires python-docx. Run it with a Python environment "
        "that already provides it, or install it with pip. "
        f"Import error: {exc}"
    ) from exc


DRAFT_MARKERS = (
    "【姓名】",
    "【手机】",
    "【邮箱】",
    "【学校名称】",
    "【公司全称】",
    "【项目名称",
    "【目标岗位",
    "待补充",
    "待确认",
    "【待确认】",
    "【待补充】",
    "TODO",
    "TBD",
    "本文档基于通用底稿",
    "通用底稿",
    "素材库",
    "JD 定制简历",
    "匹配分析",
    "阶段 5",
)

EXPECTED_HEADINGS = ["核心优势", "教育背景", "工作经历", "项目经历", "专业技能", "其他信息"]

RELEASE_BANNED = ("jd", "定制", "底稿", "素材", "草稿", "内部", "模板", "匹配", "阶段")
RELEASE_VERSION = re.compile(r"(?i)(?:^|[^a-z])v\d+(?:\.\d+)?")
LOCAL_PATH_PATTERN = re.compile(r"(?i)(?:[a-z]:\\|/users/|/home/|file://)")


class Report:
    def __init__(self) -> None:
        self.checks: list[dict[str, str]] = []
        self.stats: dict[str, Any] = {}

    def add(self, status: str, code: str, detail: str) -> None:
        self.checks.append({"status": status, "code": code, "detail": detail})

    @property
    def passed(self) -> bool:
        return not any(check["status"] == "FAIL" for check in self.checks)

    def to_dict(self) -> dict[str, Any]:
        return {
            "tool": "preflight",
            "schema_version": 1,
            "passed": self.passed,
            "hard_failures": sum(c["status"] == "FAIL" for c in self.checks),
            "warnings": sum(c["status"] == "WARN" for c in self.checks),
            "checks": self.checks,
            "stats": self.stats,
        }


def _all_paragraphs(doc: Any) -> Iterable[Any]:
    yield from doc.paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs


def _docx_text(doc: Any) -> str:
    return "\n".join(paragraph.text for paragraph in _all_paragraphs(doc))


def _normalized_chars(text: str) -> str:
    normalized = unicodedata.normalize("NFKC", text)
    ignored = {"•", "\u2022", "·", "\u00b7"}
    return "".join(
        char
        for char in normalized
        if not char.isspace()
        and char not in ignored
        and unicodedata.category(char) not in {"Cf", "Cc"}
    )


def _check_page_setup(doc: Any, report: Report) -> None:
    a4_ok = True
    margins_ok = True
    recommended = True
    margins: list[dict[str, float]] = []
    for section in doc.sections:
        width = round(section.page_width.cm, 2)
        height = round(section.page_height.cm, 2)
        if abs(width - 21.0) > 0.1 or abs(height - 29.7) > 0.1:
            a4_ok = False
        values = {
            "top": section.top_margin.cm,
            "bottom": section.bottom_margin.cm,
            "left": section.left_margin.cm,
            "right": section.right_margin.cm,
        }
        margins.append({key: round(value, 2) for key, value in values.items()})
        if any(value < 1.0 for value in values.values()):
            margins_ok = False
        if (
            values["top"] < 1.45
            or values["bottom"] < 1.45
            or values["left"] < 1.75
            or values["right"] < 1.75
        ):
            recommended = False

    report.add(
        "PASS" if a4_ok else "FAIL",
        "A4_PAGE_SIZE",
        "all sections are A4" if a4_ok else "at least one section is not A4 (210 x 297 mm)",
    )
    report.add(
        "PASS" if margins_ok else "FAIL",
        "MINIMUM_MARGINS",
        "all margins are at least 1.0 cm" if margins_ok else "a margin is below the 1.0 cm hard floor",
    )
    if margins_ok and not recommended:
        report.add(
            "WARN",
            "MARGINS_BELOW_TEMPLATE_RECOMMENDATION",
            "some margins are below the standard template baseline; allowed only as an explicit compact layout",
        )
    elif margins_ok:
        report.add("PASS", "TEMPLATE_MARGINS", "margins meet the standard template baseline")
    report.stats["margins_cm"] = margins


def _check_fonts(doc: Any, report: Report, min_body_pt: float) -> None:
    sizes: list[float] = []
    for paragraph in _all_paragraphs(doc):
        for run in paragraph.runs:
            if run.text.strip() and run.font.size is not None:
                sizes.append(round(float(run.font.size.pt), 3))
    if not sizes:
        report.add("FAIL", "FONT_SIZES_MISSING", "no explicit non-empty run font sizes were found")
        return
    smallest = min(sizes)
    report.stats["font_sizes"] = {"min_pt": smallest, "max_pt": max(sizes), "sized_runs": len(sizes)}
    if smallest + 1e-6 < min_body_pt:
        report.add(
            "FAIL",
            "FONT_TOO_SMALL",
            f"minimum explicit run size {smallest:g} pt is below the {min_body_pt:g} pt floor",
        )
    else:
        report.add(
            "PASS",
            "FONT_SIZE_FLOOR",
            f"minimum explicit run size {smallest:g} pt meets the {min_body_pt:g} pt floor",
        )


def _check_layout_objects(doc: Any, report: Report) -> None:
    tables = len(doc.tables)
    images = len(doc.inline_shapes)
    report.stats["layout"] = {"tables": tables, "inline_images": images}
    if tables == 0 and images == 0:
        report.add("PASS", "NO_TABLES_OR_IMAGES", "no data tables or images")
        return
    if tables == 1 and images == 1:
        table = doc.tables[0]
        if len(table.rows) == 1 and len(table.columns) == 2:
            report.add(
                "PASS",
                "PHOTO_HEADER_LAYOUT",
                "one 1x2 header table plus one inline image (visual borders remain a manual check)",
            )
            return
        report.add("FAIL", "UNEXPECTED_TABLE_STRUCTURE", "the only allowed table must be a 1x2 photo header")
        return
    report.add(
        "FAIL",
        "UNEXPECTED_TABLES_OR_IMAGES",
        f"found {tables} table(s) and {images} image(s); only an optional 1x2 photo header is allowed",
    )


def _read_forbidden(path: Path | None) -> list[str]:
    if path is None:
        return []
    terms: list[str] = []
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        term = line.strip()
        if term and not term.startswith("#"):
            terms.append(term)
    return terms


def _check_markers(
    doc_text: str,
    report: Report,
    forbidden: list[str],
) -> None:
    found = [marker for marker in DRAFT_MARKERS if marker.casefold() in doc_text.casefold()]
    if found:
        report.add(
            "FAIL",
            "DRAFT_MARKER_FOUND",
            "unfilled placeholder or internal draft marker count: "
            + str(len(found))
            + " (values intentionally not echoed)",
        )
    else:
        report.add("PASS", "NO_DRAFT_MARKERS", "no placeholder or internal draft marker found")

    folded = doc_text.casefold()
    hits = sum(term.casefold() in folded for term in forbidden)
    if hits:
        report.add(
            "FAIL",
            "EXTERNAL_FORBIDDEN_TERM_FOUND",
            f"{hits} externally supplied forbidden term(s) found (values intentionally not echoed)",
        )
    elif forbidden:
        report.add("PASS", "EXTERNAL_FORBIDDEN_TERMS", "no externally supplied forbidden term found")


def _check_metadata(doc: Any, path: Path, report: Report, expect_author: str | None) -> None:
    props = doc.core_properties
    fields = {
        "author": str(props.author or ""),
        "last_modified_by": str(props.last_modified_by or ""),
        "comments": str(props.comments or ""),
        "title": str(props.title or ""),
        "subject": str(props.subject or ""),
        "keywords": str(props.keywords or ""),
        "category": str(props.category or ""),
        "content_status": str(props.content_status or ""),
        "identifier": str(props.identifier or ""),
        "version": str(props.version or ""),
    }
    comments_empty = fields["comments"] == ""
    report.add(
        "PASS" if comments_empty else "FAIL",
        "COMMENTS_EMPTY",
        "DOCX comments is empty" if comments_empty else "DOCX comments is not empty",
    )

    package_text = ""
    try:
        with zipfile.ZipFile(path, "r") as archive:
            for member in ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"):
                if member in archive.namelist():
                    package_text += archive.read(member).decode("utf-8", errors="ignore")
    except (OSError, zipfile.BadZipFile):
        package_text = ""
    generator_leak = "python-docx" in package_text.casefold() or "generated by python-docx" in package_text.casefold()
    report.add(
        "PASS" if not generator_leak else "FAIL",
        "GENERATOR_METADATA_SCRUBBED",
        "no python-docx generator marker in package properties"
        if not generator_leak
        else "python-docx generator marker remains in package properties",
    )

    local_path_leak = any(LOCAL_PATH_PATTERN.search(value) for value in fields.values())
    report.add(
        "PASS" if not local_path_leak else "FAIL",
        "NO_LOCAL_PATH_IN_METADATA",
        "no local filesystem path found in core properties"
        if not local_path_leak
        else "a local filesystem path appears in core properties",
    )

    if expect_author is not None:
        matches = fields["author"] == expect_author and fields["last_modified_by"] == expect_author
        report.add(
            "PASS" if matches else "FAIL",
            "EXPECTED_AUTHOR",
            "author and last_modified_by match the expected value"
            if matches
            else "author or last_modified_by does not match the expected value",
        )


def _check_headings(doc: Any, report: Report) -> None:
    found = [p.text.strip() for p in doc.paragraphs if p.text.strip() in EXPECTED_HEADINGS]
    if found == EXPECTED_HEADINGS:
        report.add("PASS", "STANDARD_MODULE_ORDER", "all six default module headings found in order")
    else:
        report.add(
            "WARN",
            "STANDARD_MODULE_ORDER_DIFFERS",
            "the six default module headings were not found exactly once in the standard order; review any intentional change",
        )
    report.stats["module_heading_count"] = len(found)


def _check_pdf(pdf_path: Path, doc_text: str, max_pages: int, report: Report) -> None:
    if not pdf_path.is_file():
        report.add("FAIL", "PDF_NOT_FOUND", "PDF path does not exist")
        return
    try:
        from pypdf import PdfReader
    except ImportError:
        report.add("FAIL", "PDF_READER_MISSING", "pypdf is required when --pdf is supplied")
        return
    try:
        reader = PdfReader(str(pdf_path))
    except Exception as exc:  # pypdf raises several parser-specific types
        report.add("FAIL", "PDF_UNREADABLE", f"PDF could not be parsed ({type(exc).__name__})")
        return
    if reader.is_encrypted:
        report.add("FAIL", "PDF_ENCRYPTED", "PDF is encrypted")
        return
    pages = len(reader.pages)
    report.stats["pdf_pages"] = pages
    if 1 <= pages <= max_pages:
        report.add("PASS", "PDF_PAGE_COUNT", f"{pages} page(s), within the {max_pages}-page limit")
    else:
        report.add("FAIL", "PDF_PAGE_COUNT", f"{pages} page(s), outside the 1..{max_pages} limit")

    pdf_text = ""
    try:
        pdf_text = "\n".join((page.extract_text() or "") for page in reader.pages)
    except Exception as exc:
        report.add("FAIL", "PDF_TEXT_EXTRACTION_FAILED", f"text extraction failed ({type(exc).__name__})")
        return
    compact_pdf = _normalized_chars(pdf_text)
    has_replacement = "\ufffd" in pdf_text
    if len(compact_pdf) >= 50 and not has_replacement:
        report.add("PASS", "PDF_TEXT_EXTRACTABLE", f"{len(compact_pdf)} normalized characters extracted without replacement glyphs")
    else:
        report.add(
            "FAIL",
            "PDF_TEXT_NOT_EXTRACTABLE",
            "too little extractable text or replacement glyphs found; text may be rasterized or font encoding broken",
        )

    pdf_meta = " ".join(str(value) for value in (reader.metadata or {}).values())
    pdf_generator_leak = "python-docx" in pdf_meta.casefold()
    report.add(
        "PASS" if not pdf_generator_leak else "FAIL",
        "PDF_METADATA_CLEAN",
        "no python-docx generator marker found in PDF metadata"
        if not pdf_generator_leak
        else "python-docx generator marker found in PDF metadata",
    )

    doc_chars = _normalized_chars(doc_text)
    if doc_chars and compact_pdf:
        doc_counter = Counter(doc_chars)
        pdf_counter = Counter(compact_pdf)
        common = sum((doc_counter & pdf_counter).values())
        coverage = common / max(len(doc_chars), len(compact_pdf))
        report.stats["pdf_docx_text_coverage"] = round(coverage, 4)
        if coverage >= 0.98:
            report.add(
                "PASS",
                "PDF_DOCX_TEXT_PARITY",
                f"normalized character coverage {coverage:.2%} (multiset check; reading order not proven)",
            )
        else:
            report.add(
                "FAIL",
                "PDF_DOCX_TEXT_MISMATCH",
                f"normalized character coverage {coverage:.2%} is below 98%; PDF and DOCX may be different versions",
            )
    else:
        report.add("FAIL", "PDF_DOCX_PARITY_NOT_CHECKABLE", "one side has no extractable normalized text")


def _check_release_name(name: str, report: Report) -> None:
    folded = name.casefold()
    hit_word = any(token.casefold() in folded for token in RELEASE_BANNED)
    hit_version = RELEASE_VERSION.search(name) is not None
    if hit_word or hit_version:
        report.add(
            "FAIL",
            "RELEASE_FILENAME_INTERNAL",
            "release filename still carries an internal draft/version token",
        )
    else:
        report.add("PASS", "RELEASE_FILENAME_CLEAN", "release filename has no common internal draft/version token")


def run(
    docx_path: Path,
    pdf_path: Path | None,
    *,
    max_pages: int,
    min_body_pt: float,
    expect_author: str | None,
    forbidden_file: Path | None,
    release_name: bool,
) -> Report:
    report = Report()
    if not docx_path.is_file():
        report.add("FAIL", "DOCX_NOT_FOUND", "DOCX path does not exist")
        return report
    try:
        doc = Document(str(docx_path))
    except Exception as exc:
        report.add("FAIL", "DOCX_UNREADABLE", f"DOCX could not be opened ({type(exc).__name__})")
        return report
    report.add("PASS", "DOCX_READABLE", "DOCX opened and parsed")

    _check_page_setup(doc, report)
    _check_fonts(doc, report, min_body_pt)
    _check_layout_objects(doc, report)
    _check_headings(doc, report)

    doc_text = _docx_text(doc)
    _check_markers(doc_text, report, _read_forbidden(forbidden_file))
    _check_metadata(doc, docx_path, report, expect_author)
    if release_name:
        _check_release_name(docx_path.name, report)

    if pdf_path is None:
        report.add("WARN", "PDF_NOT_PROVIDED", "intermediate build only; a rendered PDF is required before delivery")
    else:
        _check_pdf(pdf_path, doc_text, max_pages, report)
    return report


def _print_human(report: Report) -> None:
    for check in report.checks:
        print(f"[{check['status']}] {check['code']}: {check['detail']}")
    print(
        f"RESULT={'PASS' if report.passed else 'FAIL'} "
        f"failures={sum(c['status'] == 'FAIL' for c in report.checks)} "
        f"warnings={sum(c['status'] == 'WARN' for c in report.checks)}"
    )


def _parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--docx", required=True, type=Path)
    parser.add_argument("--pdf", type=Path)
    parser.add_argument("--max-pages", type=int, default=2)
    parser.add_argument("--min-body-pt", type=float, default=9.5)
    parser.add_argument("--expect-author")
    parser.add_argument("--forbidden-terms-file", type=Path)
    parser.add_argument("--release-name", action="store_true")
    parser.add_argument("--json", action="store_true", dest="as_json")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = _parse_args(argv)
    if args.max_pages < 1:
        print("ERROR: --max-pages must be at least 1", file=sys.stderr)
        return 2
    if args.min_body_pt <= 0:
        print("ERROR: --min-body-pt must be positive", file=sys.stderr)
        return 2
    try:
        report = run(
            args.docx,
            args.pdf,
            max_pages=args.max_pages,
            min_body_pt=args.min_body_pt,
            expect_author=args.expect_author,
            forbidden_file=args.forbidden_terms_file,
            release_name=args.release_name,
        )
    except OSError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    if args.as_json:
        print(json.dumps(report.to_dict(), ensure_ascii=True, indent=2))
    else:
        _print_human(report)
    return 0 if report.passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
