"""
AGU DOCX Reference Checker
==========================

Single-file Python CLI for checking whether a `.docx` manuscript follows the
core AGU citation/reference expectations.

This script is designed for direct distribution as one file. It only uses the
Python standard library and reads `.docx` files by parsing the Office XML
archive directly.

Quick start
-----------

Run against a specific manuscript:

    python agu_ref_checker.py paper.docx

If the current directory contains exactly one `.docx`, the path is optional:

    python agu_ref_checker.py

Save the full report as JSON:

    python agu_ref_checker.py paper.docx --json report.json

Force colored diagnostics:

    python agu_ref_checker.py paper.docx --color always

List all available checks:

    python agu_ref_checker.py --list-checks

Enable or disable specific checks:

    python agu_ref_checker.py paper.docx --skip MISSING_DOI
    python agu_ref_checker.py paper.docx --check MISSING_REFERENCE_ENTRY

What it checks
--------------

- Missing reference entries for cited works
- Reference entries that are listed in the main `References` section but never cited
- Missing or malformed `References` heading
- Citation formatting issues such as:
  - numeric citations in an author-date manuscript
  - missing comma before the year in author-year citations
  - `and` vs `&` misuse
  - multiple citations in one parenthesis without semicolons
- Reference formatting issues such as:
  - malformed author-year structure
  - abbreviated journal titles
  - missing DOI/URL
  - unsupported publication status text
  - alphabetical ordering problems
  - possible year-suffix conflicts like 2024a / 2024b

AGU-specific behavior
---------------------

- `References From the Supporting Information` is parsed separately from the
  main `References` list.
- Supporting-information references are checked for formatting and ordering,
  but they are not required to be cited in the manuscript body.
- Figure and table captions placed after the reference sections are still
  scanned for citations, matching common AGU manuscript layout.
- `REFERENCE_TITLE_CASE` is intentionally disabled by default because many
  manuscripts currently use title-style capitalization in practice. You can
  explicitly enable it with `--check REFERENCE_TITLE_CASE`.

Output behavior
---------------

- Diagnostics use logical `line:column` positions based on extracted `.docx`
  text, not Word's rendered page layout.
- Reports include source snippets, highlighted spans, rules, and suggested fixes.
- Terminal output supports `--color auto|always|never`.

Notes
-----

- Deleted tracked-change text is ignored.
- Checks are heuristic in several places; use the tool as a strong screening
  pass, then confirm edge cases manually.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import unicodedata
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Iterator, Sequence
from xml.etree import ElementTree as ET

WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": WORD_NS}
YEAR_RE = re.compile(r"\b(?:19|20)\d{2}[a-z]?\b")
DOI_RE = re.compile(r"(https?://doi\.org/[^\s)]+|10\.\d{4,9}/[^\s)]+)", re.IGNORECASE)
UNAVAILABLE_RE = re.compile(
    r"\b(?:submitted|under review|in press|personal communication|unpublished)\b",
    re.IGNORECASE,
)
WS_RE = re.compile(r"\s+")
NUMBERED_CITATION_RE = re.compile(r"\[(?:\d+\s*(?:[-,]\s*\d+\s*)*)\]")
AUTHOR_SPLIT_RE = re.compile(r"\s*(?:,?\s+and\s+|,?\s*&\s*|,\s*)\s*", re.IGNORECASE)
LEADING_INITIALS_RE = re.compile(r"^(?:[A-Z](?:\.-?[A-Z])?\.?\s+)+")
TITLE_WORD_RE = re.compile(r"[A-Za-z][A-Za-z'\-]*")
YEAR_GROUP_RE = re.compile(r"(?:19|20)\d{2}[a-z]?(?:\s*,\s*(?:19|20)\d{2}[a-z]?)*")

AUTHOR_WORD = r"[A-Z][\w'.\-]*"
LOWER_PARTICLE = r"(?:d[aeiou]|de|del|della|der|di|du|la|le|van|von)"
NAME_PART = rf"(?:{AUTHOR_WORD}|{LOWER_PARTICLE})"
INITIAL = r"(?:[A-Z](?:\.-?[A-Z])?\.?)"
NAME = rf"(?:{INITIAL}\s+)*{AUTHOR_WORD}(?:\s+{NAME_PART})*"
AUTHOR_LIST = rf"{NAME}(?:\s*,\s*{NAME})*(?:\s*(?:&|and)\s*{NAME})?(?:\s*,?\s*et al\.)?"
UNICODE_LETTER = r"[^\W\d_]"
SURNAME_WORD = rf"{UNICODE_LETTER}(?:{UNICODE_LETTER}|['\-])*"
SURNAME_SEQUENCE = rf"{SURNAME_WORD}(?:\s+{SURNAME_WORD})*"

PAREN_CITATION_RE = re.compile(
    rf"(?P<authors>{AUTHOR_LIST})\s*,\s*(?P<years>{YEAR_GROUP_RE.pattern})",
)
PAREN_CITATION_MISSING_COMMA_RE = re.compile(
    rf"(?P<authors>{AUTHOR_LIST})\s+(?P<years>{YEAR_GROUP_RE.pattern})",
)
NARRATIVE_CITATION_RE = re.compile(
    rf"(?P<authors>{AUTHOR_LIST})\s*\((?P<years>{YEAR_GROUP_RE.pattern})(?:\s*,\s*(?:https?://doi\.org/[^\s)]+|10\.\d{{4,9}}/[^\s)]+))?\)",
)
AUTHOR_BLOCK_RE = re.compile(r"^(?P<authors>.+?)\s*\((?P<year>(?:19|20)\d{2}[a-z]?)\)")
SURNAME_GIVEN_RE = re.compile(
    rf"(?:^|,\s+|&\s+|and\s+)({SURNAME_SEQUENCE}),\s*([^,&;]+)"
)
SURNAME_INITIALS_RE = re.compile(
    rf"(?:^|,\s+|&\s+|and\s+)({SURNAME_SEQUENCE})\s+(?:[A-Z]\.)+(?=(?:,\s+(?:[A-Za-z]|&|and\b))|$)"
)
INITIALS_SURNAME_RE = re.compile(
    rf"(?:^|,\s+|&\s+|and\s+)(?:[A-Z]\.\s+)+({SURNAME_SEQUENCE})"
)
ABBREVIATED_PERIODICAL_TOKEN_RE = re.compile(r"\b[A-Z][a-z]{0,5}\.")
LEADING_CITATION_INITIAL_RE = re.compile(r"^\s*([A-Z])\.\s+")
FIRST_AUTHOR_COMMA_RE = re.compile(
    rf"^\s*({SURNAME_SEQUENCE}),\s*([A-Z])", re.IGNORECASE
)
FIRST_AUTHOR_SURNAME_INITIAL_RE = re.compile(
    rf"^\s*({SURNAME_SEQUENCE})\s+([A-Z])\.", re.IGNORECASE
)
FIRST_AUTHOR_INITIAL_SURNAME_RE = re.compile(
    rf"^\s*([A-Z])\.\s+({SURNAME_SEQUENCE})", re.IGNORECASE
)
SUPPORTING_INFO_REFERENCES_HEADING = "referencesfromthesupportinginformation"

CHECK_REGISTRY: dict[str, tuple[str, str]] = {
    "NO_REFERENCES_HEADING": ("error", "Missing References heading"),
    "MISSING_REFERENCE_ENTRY": (
        "error",
        "Citation without matching main References entry",
    ),
    "REFERENCE_PARSE_FAILED": (
        "error",
        "Reference entry does not parse as AGU author-year format",
    ),
    "UNAVAILABLE_REFERENCE": (
        "error",
        "Reference entry uses an unsupported publication status",
    ),
    "NUMERIC_CITATION_STYLE": (
        "warning",
        "Numeric citation markers in author-date manuscript",
    ),
    "PARENTHETICAL_AND": (
        "warning",
        "Parenthetical citation uses 'and' instead of '&'",
    ),
    "MISSING_AUTHOR_YEAR_COMMA": (
        "warning",
        "Author-year citation is missing the comma before the year",
    ),
    "MULTIPLE_CITATIONS_NO_SEMICOLON": (
        "warning",
        "Multiple citations in one parenthesis without semicolons",
    ),
    "NARRATIVE_AMPERSAND": ("warning", "Narrative citation uses '&' instead of 'and'"),
    "REFERENCE_AND": ("warning", "Reference entry uses 'and' instead of '&'"),
    "REFERENCE_TITLE_CASE": ("warning", "Reference title likely not in sentence case"),
    "ABBREVIATED_JOURNAL_TITLE": ("warning", "Journal title appears abbreviated"),
    "MISSING_DOI": ("warning", "Reference entry is missing DOI or URL"),
    "REFERENCE_ORDER": ("warning", "Reference entry is out of AGU sort order"),
    "YEAR_SUFFIX_MAY_BE_REQUIRED": ("warning", "Year suffix a/b/c may be required"),
    "AMBIGUOUS_CITATION": ("warning", "Citation maps to multiple references"),
    "UNCITED_REFERENCE": ("warning", "Main References entry is never cited"),
}
DEFAULT_DISABLED_CHECKS: frozenset[str] = frozenset({"REFERENCE_TITLE_CASE"})


def qn(name: str) -> str:
    return f"{{{WORD_NS}}}{name}"


@dataclass(frozen=True)
class Paragraph:
    part: str
    index: int
    line_number: int
    text: str


@dataclass(frozen=True)
class CitationMention:
    kind: str
    raw: str
    authors_raw: str
    years: tuple[str, ...]
    author_tokens: tuple[str, ...]
    uses_et_al: bool
    first_author_initial: str | None
    line_number: int
    source_text: str
    span_start: int
    span_end: int
    paragraph_index: int
    part: str
    context: str


@dataclass
class ReferenceEntry:
    raw: str
    paragraph_index: int
    line_number: int
    part: str
    section: str
    authors_block: str | None
    year: str | None
    surnames: tuple[str, ...]
    first_author_initial: str | None
    title: str | None
    source: str | None
    doi: str | None
    format_flags: list[str] = field(default_factory=list)


@dataclass
class Issue:
    severity: str
    code: str
    message: str
    part: str | None = None
    line: int | None = None
    column: int | None = None
    end_column: int | None = None
    source_line: str | None = None
    label: str | None = None
    suggestion: str | None = None
    rule: str | None = None


@dataclass
class AnalysisReport:
    file: str
    reference_count: int
    main_reference_count: int
    supporting_reference_count: int
    citation_occurrence_count: int
    unique_citation_count: int
    errors: list[Issue]
    warnings: list[Issue]
    matched_reference_count: int

    def to_dict(self) -> dict:
        return asdict(self)


def normalize_space(text: str) -> str:
    text = text.replace("\u00a0", " ").replace("\u2009", " ").replace("\u202f", " ")
    return WS_RE.sub(" ", text).strip()


def fold_text(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text)
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    normalized = normalized.lower().replace("&", "and")
    return re.sub(r"[^a-z0-9]+", "", normalized)


def clip(text: str, width: int = 160) -> str:
    clean = normalize_space(text)
    if len(clean) <= width:
        return clean
    return clean[: width - 3].rstrip() + "..."


def display_part_name(part: str | None) -> str:
    labels = {
        "document": "document",
        "footnote": "footnote",
        "endnote": "endnote",
    }
    return labels.get(part or "", part or "document")


def normalize_span(text: str, start: int | None, end: int | None) -> tuple[int, int]:
    if not text:
        return 0, 1
    actual_start = 0 if start is None else max(0, min(start, len(text) - 1))
    actual_end = (
        len(text) if end is None else max(actual_start + 1, min(end, len(text)))
    )
    return actual_start, actual_end


def find_span(text: str, needle: str | None) -> tuple[int, int]:
    if not needle:
        return normalize_span(text, 0, None)
    index = text.find(needle)
    if index < 0:
        return normalize_span(text, 0, None)
    return normalize_span(text, index, index + len(needle))


def spans_overlap(start_a: int, end_a: int, start_b: int, end_b: int) -> bool:
    return start_a < end_b and start_b < end_a


def make_issue(
    severity: str,
    code: str,
    message: str,
    *,
    part: str | None,
    line: int | None,
    source_line: str | None,
    start: int | None = None,
    end: int | None = None,
    label: str | None = None,
    suggestion: str | None = None,
    rule: str | None = None,
) -> Issue:
    column = None
    end_column = None
    if source_line is not None:
        start, end = normalize_span(source_line, start, end)
        column = start + 1
        end_column = end
    return Issue(
        severity=severity,
        code=code,
        message=message,
        part=part,
        line=line,
        column=column,
        end_column=end_column,
        source_line=source_line,
        label=label,
        suggestion=suggestion,
        rule=rule,
    )


def extract_visible_text(node: ET.Element) -> Iterator[str]:
    tag = node.tag
    if tag in {qn("del"), qn("delText"), qn("instrText"), qn("moveFrom")}:
        return
    if tag == qn("t"):
        if node.text:
            yield node.text
        return
    if tag == qn("tab"):
        yield "\t"
        return
    if tag in {qn("br"), qn("cr")}:
        yield "\n"
        return
    for child in node:
        yield from extract_visible_text(child)


def load_docx_paragraphs(docx_path: Path) -> list[Paragraph]:
    parts = [
        ("word/document.xml", "document"),
        ("word/footnotes.xml", "footnote"),
        ("word/endnotes.xml", "endnote"),
    ]
    paragraphs: list[Paragraph] = []
    with zipfile.ZipFile(docx_path) as archive:
        for xml_name, part_name in parts:
            if xml_name not in archive.namelist():
                continue
            root = ET.fromstring(archive.read(xml_name))
            para_index = 0
            for para in root.findall(".//w:p", NS):
                text = normalize_space("".join(extract_visible_text(para)))
                if not text:
                    continue
                paragraphs.append(
                    Paragraph(
                        part=part_name,
                        index=para_index,
                        line_number=para_index + 1,
                        text=text,
                    )
                )
                para_index += 1
    return paragraphs


def find_reference_heading(paragraphs: Sequence[Paragraph]) -> int | None:
    for idx, paragraph in enumerate(paragraphs):
        label = fold_text(paragraph.text)
        if label in {"references", "reference"}:
            return idx
    return None


def collect_reference_sections(
    document_paragraphs: Sequence[Paragraph], heading_index: int
) -> tuple[list[Paragraph], list[Paragraph], list[Paragraph]]:
    main_reference_paragraphs: list[Paragraph] = []
    supporting_reference_paragraphs: list[Paragraph] = []
    post_reference_paragraphs: list[Paragraph] = []
    current_section = main_reference_paragraphs
    after_heading = document_paragraphs[heading_index + 1 :]
    for paragraph in after_heading:
        label = fold_text(paragraph.text)
        if label == SUPPORTING_INFO_REFERENCES_HEADING:
            current_section = supporting_reference_paragraphs
            continue
        if re.match(r"^(table|figure)\s+\d+", paragraph.text, re.IGNORECASE):
            post_reference_paragraphs.append(paragraph)
            current_section = post_reference_paragraphs
            continue
        current_section.append(paragraph)
    return (
        main_reference_paragraphs,
        supporting_reference_paragraphs,
        post_reference_paragraphs,
    )


def split_years(text: str) -> tuple[str, ...]:
    return tuple(
        part.strip() for part in text.split(",") if YEAR_RE.fullmatch(part.strip())
    )


def normalize_author_token(token: str) -> str:
    token = normalize_space(token)
    token = re.sub(
        r"\b(?:e\.g\.|i\.e\.|cf\.|see also|see|compare|for example)\b[:,]?\s*",
        "",
        token,
        flags=re.IGNORECASE,
    )
    token = re.sub(r"['`]s$", "", token)
    token = re.sub(r"\bet\s+al\.?", "", token, flags=re.IGNORECASE)
    token = LEADING_INITIALS_RE.sub("", token)
    token = token.strip(" ,;:.()[]{}")
    return fold_text(token)


def split_author_tokens(authors_raw: str) -> tuple[str, ...]:
    cleaned = re.sub(r"\bet\s+al\.?", "", authors_raw, flags=re.IGNORECASE)
    pieces = [normalize_author_token(piece) for piece in AUTHOR_SPLIT_RE.split(cleaned)]
    return tuple(piece for piece in pieces if piece)


def extract_citation_initial(authors_raw: str) -> str | None:
    match = LEADING_CITATION_INITIAL_RE.match(authors_raw)
    return match.group(1).lower() if match else None


def iter_parenthetical_segments(text: str) -> Iterator[tuple[str, int, int]]:
    depth = 0
    start = -1
    for index, char in enumerate(text):
        if char == "(":
            if depth == 0:
                start = index
            depth += 1
        elif char == ")" and depth:
            depth -= 1
            if depth == 0 and start >= 0:
                yield text[start + 1 : index], start, index + 1


def extract_citations(
    paragraphs: Sequence[Paragraph],
) -> tuple[list[CitationMention], list[Issue]]:
    mentions: list[CitationMention] = []
    issues: list[Issue] = []
    for paragraph in paragraphs:
        numeric_match = NUMBERED_CITATION_RE.search(paragraph.text)
        if numeric_match:
            issues.append(
                make_issue(
                    severity="warning",
                    code="NUMERIC_CITATION_STYLE",
                    message="Numeric citation markers were found; AGU expects author-date citations.",
                    part=paragraph.part,
                    line=paragraph.line_number,
                    source_line=paragraph.text,
                    start=numeric_match.start(),
                    end=numeric_match.end(),
                    label="numeric citation style is not allowed here",
                    suggestion="Replace the bracketed number with an author-date citation such as '(Smith, 2020)'.",
                    rule="AGU uses author-date citations instead of numeric reference markers.",
                )
            )

        parenthetical_hits: list[tuple[str, str]] = []
        for segment, start, end in iter_parenthetical_segments(paragraph.text):
            if not YEAR_RE.search(segment):
                continue
            matches = list(PAREN_CITATION_RE.finditer(segment))
            for match in matches:
                authors_raw = normalize_space(match.group("authors"))
                years = split_years(match.group("years"))
                author_tokens = split_author_tokens(authors_raw)
                if not years or not author_tokens:
                    continue
                raw_text = paragraph.text[start:end]
                absolute_start = start + 1 + match.start()
                absolute_end = start + 1 + match.end()
                mentions.append(
                    CitationMention(
                        kind="parenthetical",
                        raw=raw_text,
                        authors_raw=authors_raw,
                        years=years,
                        author_tokens=author_tokens,
                        uses_et_al="et al." in authors_raw.lower(),
                        first_author_initial=extract_citation_initial(authors_raw),
                        line_number=paragraph.line_number,
                        source_text=paragraph.text,
                        span_start=absolute_start,
                        span_end=absolute_end,
                        paragraph_index=paragraph.index,
                        part=paragraph.part,
                        context=clip(paragraph.text),
                    )
                )
                parenthetical_hits.append((authors_raw, raw_text))
                if " and " in authors_raw.lower():
                    issues.append(
                        make_issue(
                            severity="warning",
                            code="PARENTHETICAL_AND",
                            message="Parenthetical citations should use '&' instead of 'and' in AGU style.",
                            part=paragraph.part,
                            line=paragraph.line_number,
                            source_line=paragraph.text,
                            start=absolute_start,
                            end=absolute_end,
                            label="use '&' inside a parenthetical citation",
                            suggestion=f"Change '{authors_raw}' to '{authors_raw.replace(' and ', ' & ')}'.",
                            rule="AGU uses '&' between authors inside parenthetical citations.",
                        )
                    )

            malformed_matches = [
                match
                for match in PAREN_CITATION_MISSING_COMMA_RE.finditer(segment)
                if not any(
                    spans_overlap(
                        match.start(), match.end(), valid.start(), valid.end()
                    )
                    for valid in matches
                )
            ]
            for match in malformed_matches:
                authors_raw = normalize_space(match.group("authors"))
                years = split_years(match.group("years"))
                author_tokens = split_author_tokens(authors_raw)
                if not years or not author_tokens:
                    continue
                raw_text = paragraph.text[start:end]
                absolute_start = start + 1 + match.start()
                absolute_end = start + 1 + match.end()
                mentions.append(
                    CitationMention(
                        kind="parenthetical",
                        raw=raw_text,
                        authors_raw=authors_raw,
                        years=years,
                        author_tokens=author_tokens,
                        uses_et_al="et al." in authors_raw.lower(),
                        first_author_initial=extract_citation_initial(authors_raw),
                        line_number=paragraph.line_number,
                        source_text=paragraph.text,
                        span_start=absolute_start,
                        span_end=absolute_end,
                        paragraph_index=paragraph.index,
                        part=paragraph.part,
                        context=clip(paragraph.text),
                    )
                )
                issues.append(
                    make_issue(
                        severity="warning",
                        code="MISSING_AUTHOR_YEAR_COMMA",
                        message="Author-year citations should include a comma before the year.",
                        part=paragraph.part,
                        line=paragraph.line_number,
                        source_line=paragraph.text,
                        start=absolute_start,
                        end=absolute_end,
                        label="insert a comma between the author list and year",
                        suggestion=f"Rewrite this citation as '{authors_raw}, {', '.join(years)}'.",
                        rule="AGU author-date citations use a comma between the author name(s) and the year.",
                    )
                )

            if len(matches) + len(malformed_matches) > 1 and ";" not in segment:
                distinct_authors = {
                    normalize_space(match.group("authors")) for match in matches
                }
                distinct_authors.update(
                    normalize_space(match.group("authors"))
                    for match in malformed_matches
                )
                if len(distinct_authors) > 1:
                    issues.append(
                        make_issue(
                            severity="warning",
                            code="MULTIPLE_CITATIONS_NO_SEMICOLON",
                            message="Multiple parenthetical citations should be separated with semicolons.",
                            part=paragraph.part,
                            line=paragraph.line_number,
                            source_line=paragraph.text,
                            start=start,
                            end=end,
                            label="multiple citations need semicolons between them",
                            suggestion="Separate each cited work with ';' inside the same parentheses.",
                            rule="AGU separates multiple works in one parenthetical citation with semicolons.",
                        )
                    )

        for match in NARRATIVE_CITATION_RE.finditer(paragraph.text):
            raw_text = match.group(0)
            if any(raw_text == hit_raw for _, hit_raw in parenthetical_hits):
                continue
            authors_raw = normalize_space(match.group("authors"))
            years = split_years(match.group("years"))
            author_tokens = split_author_tokens(authors_raw)
            if not years or not author_tokens:
                continue
            absolute_start, absolute_end = match.span()
            mentions.append(
                CitationMention(
                    kind="narrative",
                    raw=raw_text,
                    authors_raw=authors_raw,
                    years=years,
                    author_tokens=author_tokens,
                    uses_et_al="et al." in authors_raw.lower(),
                    first_author_initial=extract_citation_initial(authors_raw),
                    line_number=paragraph.line_number,
                    source_text=paragraph.text,
                    span_start=absolute_start,
                    span_end=absolute_end,
                    paragraph_index=paragraph.index,
                    part=paragraph.part,
                    context=clip(paragraph.text),
                )
            )
            if "&" in authors_raw:
                issues.append(
                    make_issue(
                        severity="warning",
                        code="NARRATIVE_AMPERSAND",
                        message="Narrative citations should use 'and' instead of '&' in AGU style.",
                        part=paragraph.part,
                        line=paragraph.line_number,
                        source_line=paragraph.text,
                        start=absolute_start,
                        end=absolute_end,
                        label="use 'and' in a narrative citation",
                        suggestion=f"Change '{authors_raw}' to '{authors_raw.replace('&', 'and')}'.",
                        rule="AGU uses 'and' in narrative citations and '&' only in parenthetical citations.",
                    )
                )

    return mentions, issues


def parse_reference_surnames(authors_block: str) -> tuple[str, ...]:
    names: list[str] = []
    seen: set[str] = set()
    for match in SURNAME_GIVEN_RE.finditer(authors_block):
        candidate = normalize_space(match.group(1))
        folded = fold_text(candidate)
        if folded and folded not in seen:
            seen.add(folded)
            names.append(candidate)

    if len(names) <= 1:
        for pattern in (SURNAME_INITIALS_RE, INITIALS_SURNAME_RE):
            for match in pattern.finditer(authors_block):
                candidate = normalize_space(match.group(1))
                folded = fold_text(candidate)
                if folded and folded not in seen:
                    seen.add(folded)
                    names.append(candidate)

    return tuple(fold_text(name) for name in names)


def extract_reference_first_author_initial(authors_block: str | None) -> str | None:
    if not authors_block:
        return None
    for pattern in (FIRST_AUTHOR_COMMA_RE, FIRST_AUTHOR_SURNAME_INITIAL_RE):
        match = pattern.match(authors_block)
        if match:
            return match.group(2).lower()
    match = FIRST_AUTHOR_INITIAL_SURNAME_RE.match(authors_block)
    if match:
        return match.group(1).lower()
    return None


def extract_reference_title_and_source(rest: str) -> tuple[str | None, str | None]:
    rest = normalize_space(rest)
    if not rest:
        return None, None

    parts = [
        part.strip() for part in re.split(r"\.\s+", rest, maxsplit=2) if part.strip()
    ]
    if not parts:
        return None, None

    title = parts[0].rstrip(".")
    source = None
    if len(parts) >= 2:
        source = parts[1].rstrip(".")
    elif "," in rest:
        title, source = [part.strip(" .") for part in rest.split(",", 1)]
    return title or None, source or None


def title_looks_non_sentence_case(title: str) -> bool:
    words = TITLE_WORD_RE.findall(title)
    if len(words) < 4:
        return False
    tail = words[1:]
    capitalized = sum(1 for word in tail if word[0].isupper())
    uppercase = sum(1 for word in tail if word.isupper())
    return capitalized >= max(3, int(len(tail) * 0.6)) or uppercase >= max(
        2, int(len(tail) * 0.4)
    )


def source_looks_abbreviated(source: str) -> bool:
    tokens = ABBREVIATED_PERIODICAL_TOKEN_RE.findall(source)
    return len(tokens) >= 2


def parse_reference_entry(paragraph: Paragraph, *, section: str) -> ReferenceEntry:
    text = normalize_space(paragraph.text)
    authors_block = None
    year = None
    surnames: tuple[str, ...] = ()
    title = None
    source = None
    doi_match = DOI_RE.search(text)
    doi = doi_match.group(1) if doi_match else None
    flags: list[str] = []

    author_year_match = AUTHOR_BLOCK_RE.search(text)
    if author_year_match:
        authors_block = normalize_space(author_year_match.group("authors"))
        year = author_year_match.group("year")
        surnames = parse_reference_surnames(authors_block)
        rest = text[author_year_match.end() :].lstrip(" .,:;")
        title, source = extract_reference_title_and_source(rest)
    else:
        flags.append("missing-author-year-block")

    if authors_block and " and " in authors_block.lower():
        flags.append("uses-and-not-ampersand")
    if title and title_looks_non_sentence_case(title):
        flags.append("title-not-sentence-case")
    if source and source_looks_abbreviated(source):
        flags.append("abbreviated-periodical-title")
    if not doi:
        flags.append("missing-doi-or-url")
    if UNAVAILABLE_RE.search(text):
        flags.append("unavailable-reference-status")

    return ReferenceEntry(
        raw=text,
        paragraph_index=paragraph.index,
        line_number=paragraph.line_number,
        part=paragraph.part,
        section=section,
        authors_block=authors_block,
        year=year,
        surnames=surnames,
        first_author_initial=extract_reference_first_author_initial(authors_block),
        title=title,
        source=source,
        doi=doi,
        format_flags=flags,
    )


def reference_sort_key(reference: ReferenceEntry) -> tuple:
    surnames = list(reference.surnames)
    first = surnames[0] if surnames else fold_text(reference.raw)
    second = surnames[1] if len(surnames) > 1 else ""
    third = surnames[2] if len(surnames) > 2 else ""
    count_bucket = 0 if len(surnames) <= 1 else 1 if len(surnames) == 2 else 2
    year_value = reference.year or "9999"
    return first, count_bucket, second, third, year_value


def reference_location(reference: ReferenceEntry) -> str:
    return f"{display_part_name(reference.part)}:{reference.line_number}"


def reference_span(
    reference: ReferenceEntry, needle: str | None = None
) -> tuple[int, int]:
    return find_span(reference.raw, needle)


def reference_identity_span(reference: ReferenceEntry) -> tuple[int, int]:
    if reference.authors_block and reference.year:
        identity = f"{reference.authors_block} ({reference.year})"
        return find_span(reference.raw, identity)
    if reference.authors_block:
        return find_span(reference.raw, reference.authors_block)
    return normalize_span(reference.raw, 0, min(len(reference.raw), 48))


def reference_issue(
    reference: ReferenceEntry,
    severity: str,
    code: str,
    message: str,
    *,
    needle: str | None = None,
    start: int | None = None,
    end: int | None = None,
    label: str | None = None,
    suggestion: str | None = None,
    rule: str | None = None,
) -> Issue:
    if needle is not None:
        start, end = reference_span(reference, needle)
    return make_issue(
        severity=severity,
        code=code,
        message=message,
        part=reference.part,
        line=reference.line_number,
        source_line=reference.raw,
        start=start,
        end=end,
        label=label,
        suggestion=suggestion,
        rule=rule,
    )


def match_citation_to_reference(
    authors: tuple[str, ...],
    year: str,
    uses_et_al: bool,
    first_author_initial: str | None,
    references: Sequence[ReferenceEntry],
) -> ReferenceEntry | None:
    if not authors:
        return None

    first_author = authors[0]
    exact_candidates = [
        ref
        for ref in references
        if ref.year == year and ref.surnames and ref.surnames[0] == first_author
    ]
    if not exact_candidates:
        return None
    if len(exact_candidates) == 1:
        return exact_candidates[0]

    filtered = exact_candidates
    if first_author_initial:
        with_initial = [
            ref for ref in filtered if ref.first_author_initial == first_author_initial
        ]
        if len(with_initial) == 1:
            return with_initial[0]
        if with_initial:
            filtered = with_initial

    if len(authors) >= 2:
        with_second = [
            ref
            for ref in filtered
            if len(ref.surnames) >= 2 and ref.surnames[1] == authors[1]
        ]
        if len(with_second) == 1:
            return with_second[0]
        if with_second:
            filtered = with_second

    if len(authors) == 1 and not uses_et_al:
        single_author = [ref for ref in filtered if len(ref.surnames) == 1]
        if len(single_author) == 1:
            return single_author[0]
        if single_author:
            filtered = single_author

    if len(authors) >= 3:
        expanded = [
            ref
            for ref in filtered
            if len(ref.surnames) >= len(authors)
            and tuple(ref.surnames[: len(authors)]) == authors
        ]
        if len(expanded) == 1:
            return expanded[0]
        if expanded:
            filtered = expanded

    unique_title_keys = {
        (fold_text(ref.title or ""), fold_text(ref.doi or ""), ref.year)
        for ref in filtered
    }
    if len(unique_title_keys) == 1:
        return filtered[0]

    return filtered[0] if len(filtered) == 1 else None


def count_reference_candidates(
    authors: tuple[str, ...],
    year: str,
    references: Sequence[ReferenceEntry],
) -> int:
    if not authors:
        return 0
    first_author = authors[0]
    return sum(
        1
        for ref in references
        if ref.year == year and ref.surnames and ref.surnames[0] == first_author
    )


def mention_issue(
    mention: CitationMention,
    severity: str,
    code: str,
    message: str,
    *,
    label: str | None = None,
    suggestion: str | None = None,
    rule: str | None = None,
) -> Issue:
    return make_issue(
        severity=severity,
        code=code,
        message=message,
        part=mention.part,
        line=mention.line_number,
        source_line=mention.source_text,
        start=mention.span_start,
        end=mention.span_end,
        label=label,
        suggestion=suggestion,
        rule=rule,
    )


def build_reference_format_issues(references: Sequence[ReferenceEntry]) -> list[Issue]:
    issues: list[Issue] = []
    for reference in references:
        if "missing-author-year-block" in reference.format_flags:
            issues.append(
                reference_issue(
                    reference,
                    severity="error",
                    code="REFERENCE_PARSE_FAILED",
                    message="This reference entry does not match the expected AGU author-year structure.",
                    label="reference entry does not parse as AGU author-year format",
                    suggestion="Rewrite this entry as 'Author, A. A., & Author, B. B. (Year). Title. Journal, volume(issue), pages. DOI'.",
                    rule="AGU references must follow an author-year structure that can be matched to in-text citations.",
                )
            )
            continue

        for flag in reference.format_flags:
            if flag == "uses-and-not-ampersand":
                authors_span = reference_span(reference, " and ")
                issues.append(
                    reference_issue(
                        reference,
                        severity="warning",
                        code="REFERENCE_AND",
                        message="Reference entries with 2-7 authors should use an ampersand before the final author.",
                        start=authors_span[0],
                        end=authors_span[1],
                        label="replace 'and' with '&' here",
                        suggestion="Use '&' before the final author name in the reference list.",
                        rule="AGU uses an ampersand before the final author in reference entries.",
                    )
                )
            elif flag == "title-not-sentence-case":
                title_span = reference_span(reference, reference.title)
                issues.append(
                    reference_issue(
                        reference,
                        severity="warning",
                        code="REFERENCE_TITLE_CASE",
                        message="Article or chapter titles should use sentence case in AGU references.",
                        start=title_span[0],
                        end=title_span[1],
                        label="title likely uses headline case here",
                        suggestion="Rewrite the title in sentence case, capitalizing only the first word, proper nouns, and standard abbreviations.",
                        rule="AGU uses sentence case for article and chapter titles in the reference list.",
                    )
                )
            elif flag == "abbreviated-periodical-title":
                source_span = reference_span(reference, reference.source)
                issues.append(
                    reference_issue(
                        reference,
                        severity="warning",
                        code="ABBREVIATED_JOURNAL_TITLE",
                        message="AGU reference style expects full journal titles instead of abbreviated periodical names.",
                        start=source_span[0],
                        end=source_span[1],
                        label="journal title appears abbreviated here",
                        suggestion="Spell out the full journal title instead of using an abbreviation.",
                        rule="AGU reference entries use full journal titles.",
                    )
                )
            elif flag == "missing-doi-or-url":
                line_end = len(reference.raw)
                issues.append(
                    reference_issue(
                        reference,
                        severity="warning",
                        code="MISSING_DOI",
                        message="No DOI or URL was found in this reference entry.",
                        start=max(0, line_end - 1),
                        end=line_end,
                        label="append DOI or stable URL at the end of this entry",
                        suggestion="Add the DOI in the form 'https://doi.org/...' or a stable URL if no DOI exists.",
                        rule="AGU expects a DOI when available, or a stable URL when a DOI does not exist.",
                    )
                )
            elif flag == "unavailable-reference-status":
                unavailable_match = UNAVAILABLE_RE.search(reference.raw)
                issues.append(
                    reference_issue(
                        reference,
                        severity="error",
                        code="UNAVAILABLE_REFERENCE",
                        message="AGU does not allow submitted, under-review, in-press, personal communication, or unpublished references without special handling.",
                        start=unavailable_match.start() if unavailable_match else None,
                        end=unavailable_match.end() if unavailable_match else None,
                        label="this publication status is not valid in the reference list",
                        suggestion="Remove this entry from the reference list or rewrite it as in-text personal communication / unpublished data if the journal allows it.",
                        rule="AGU does not treat unpublished or personal communications as standard reference-list entries.",
                    )
                )
    return issues


def build_reference_order_issues(references: Sequence[ReferenceEntry]) -> list[Issue]:
    issues: list[Issue] = []
    previous_key: tuple | None = None
    for reference in references:
        current_key = reference_sort_key(reference)
        if previous_key is not None and current_key < previous_key:
            start, end = reference_identity_span(reference)
            issues.append(
                reference_issue(
                    reference,
                    severity="warning",
                    code="REFERENCE_ORDER",
                    message="Reference list is not in AGU alphabetical order at this entry.",
                    start=start,
                    end=end,
                    label="this entry is out of alphabetical order",
                    suggestion="Move this entry so the reference list remains alphabetized by first author, then coauthors, then year.",
                    rule="AGU reference lists are sorted alphabetically by author and then by year.",
                )
            )
        previous_key = current_key

    duplicate_groups: dict[tuple[str, ...], list[ReferenceEntry]] = {}
    for reference in references:
        if not reference.year or not reference.surnames:
            continue
        year_base = reference.year[:4]
        key = tuple(reference.surnames[:6]) + (year_base,)
        duplicate_groups.setdefault(key, []).append(reference)

    for duplicates in duplicate_groups.values():
        if len(duplicates) <= 1:
            continue
        if any(not ref.year or ref.year[-1].isdigit() for ref in duplicates):
            for reference in duplicates:
                issues.append(
                    reference_issue(
                        reference,
                        severity="warning",
                        code="YEAR_SUFFIX_MAY_BE_REQUIRED",
                        message="These references appear to share the same author list and year; AGU style may require year suffixes such as a/b/c.",
                        needle=f"({reference.year})" if reference.year else None,
                        label="this year may need an a/b/c suffix",
                        suggestion="If these are distinct works by the same author set in the same year, label them 2024a/2024b in both the text and the reference list. If they are duplicates, keep only one entry.",
                        rule="AGU uses year suffixes to distinguish multiple works by the same author set in the same year.",
                    )
                )
    return issues


def validate_check_codes(codes: Sequence[str]) -> tuple[str, ...]:
    unknown = sorted({code for code in codes if code not in CHECK_REGISTRY})
    if unknown:
        raise ValueError(
            "Unknown check code(s): "
            + ", ".join(unknown)
            + ". Use --list-checks to see valid codes."
        )
    return tuple(codes)


def resolve_enabled_checks(
    include_codes: Sequence[str] | None,
    exclude_codes: Sequence[str] | None,
) -> set[str]:
    include_codes = validate_check_codes(include_codes or ())
    exclude_codes = validate_check_codes(exclude_codes or ())
    enabled = (
        set(include_codes)
        if include_codes
        else (set(CHECK_REGISTRY) - set(DEFAULT_DISABLED_CHECKS))
    )
    enabled.difference_update(exclude_codes)
    return enabled


def filter_issues(issues: Sequence[Issue], enabled_checks: set[str]) -> list[Issue]:
    return [issue for issue in issues if issue.code in enabled_checks]


def analyze_docx(
    docx_path: Path,
    *,
    enabled_checks: set[str] | None = None,
) -> AnalysisReport:
    enabled_checks = enabled_checks or (
        set(CHECK_REGISTRY) - set(DEFAULT_DISABLED_CHECKS)
    )
    paragraphs = load_docx_paragraphs(docx_path)
    document_paragraphs = [
        paragraph for paragraph in paragraphs if paragraph.part == "document"
    ]
    reference_heading_index = find_reference_heading(document_paragraphs)
    errors: list[Issue] = []
    warnings: list[Issue] = []

    if reference_heading_index is None:
        errors.append(
            make_issue(
                severity="error",
                code="NO_REFERENCES_HEADING",
                message="No 'References' heading was found in the document body.",
                part="document",
                line=document_paragraphs[-1].line_number if document_paragraphs else 1,
                source_line=document_paragraphs[-1].text
                if document_paragraphs
                else "References",
                start=0,
                end=len(document_paragraphs[-1].text)
                if document_paragraphs
                else len("References"),
                label="the manuscript ends without a References section",
                suggestion="Add a standalone 'References' heading near the end of the document, followed by the complete reference list.",
                rule="Every AGU manuscript must include a References section that contains all cited works.",
            )
        )
        return AnalysisReport(
            file=str(docx_path),
            reference_count=0,
            main_reference_count=0,
            supporting_reference_count=0,
            citation_occurrence_count=0,
            unique_citation_count=0,
            errors=filter_issues(errors, enabled_checks),
            warnings=filter_issues(warnings, enabled_checks),
            matched_reference_count=0,
        )

    body_document = document_paragraphs[:reference_heading_index]
    (
        main_reference_paragraphs,
        supporting_reference_paragraphs,
        post_reference_paragraphs,
    ) = collect_reference_sections(document_paragraphs, reference_heading_index)
    citation_paragraphs = (
        body_document
        + post_reference_paragraphs
        + [paragraph for paragraph in paragraphs if paragraph.part != "document"]
    )
    main_references = [
        parse_reference_entry(paragraph, section="main")
        for paragraph in main_reference_paragraphs
    ]
    supporting_references = [
        parse_reference_entry(paragraph, section="supporting_information")
        for paragraph in supporting_reference_paragraphs
    ]
    references = main_references + supporting_references
    citation_mentions, citation_format_issues = extract_citations(citation_paragraphs)

    initial_issues = (
        citation_format_issues
        + build_reference_format_issues(references)
        + build_reference_order_issues(main_references)
        + build_reference_order_issues(supporting_references)
    )
    for issue in initial_issues:
        (errors if issue.severity == "error" else warnings).append(issue)

    matched_reference_indices: set[int] = set()
    unique_citations: set[tuple[tuple[str, ...], str]] = set()

    for mention in citation_mentions:
        for year in mention.years:
            citation_key = (mention.author_tokens, year)
            unique_citations.add(citation_key)
            match = match_citation_to_reference(
                mention.author_tokens,
                year,
                mention.uses_et_al,
                mention.first_author_initial,
                main_references,
            )
            if match is None:
                candidate_count = count_reference_candidates(
                    mention.author_tokens, year, main_references
                )
                if candidate_count > 1:
                    warnings.append(
                        mention_issue(
                            mention,
                            severity="warning",
                            code="AMBIGUOUS_CITATION",
                            message=f"Citation '{mention.authors_raw}, {year}' matches multiple reference entries. Add author initials or deduplicate the reference list.",
                            label="this citation is ambiguous against multiple references",
                            suggestion="Disambiguate the in-text citation by adding initials to the surname in the manuscript, or remove duplicate/overlapping reference entries.",
                            rule="When multiple works would collapse to the same author-year form, AGU requires disambiguation.",
                        )
                    )
                else:
                    errors.append(
                        mention_issue(
                            mention,
                            severity="error",
                            code="MISSING_REFERENCE_ENTRY",
                            message=f"No matching reference entry was found for citation '{mention.authors_raw}, {year}'.",
                            label="this citation has no matching entry in References",
                            suggestion=f"Add the full reference for '{mention.authors_raw} ({year})' to the References section, or correct the author/year in the citation.",
                            rule="Every in-text citation in an AGU manuscript must appear in the References list.",
                        )
                    )
            else:
                matched_reference_indices.add(main_references.index(match))

    for index, reference in enumerate(main_references):
        if index in matched_reference_indices:
            continue
        start, end = reference_identity_span(reference)
        warnings.append(
            reference_issue(
                reference,
                severity="warning",
                code="UNCITED_REFERENCE",
                message="This reference entry does not appear to be cited in the manuscript text.",
                start=start,
                end=end,
                label="this reference is listed but never cited",
                suggestion="Either cite this work in the manuscript body or remove it from the References list.",
                rule="AGU reference lists should contain only works that are cited in the manuscript.",
            )
        )

    return AnalysisReport(
        file=str(docx_path),
        reference_count=len(references),
        main_reference_count=len(main_references),
        supporting_reference_count=len(supporting_references),
        citation_occurrence_count=len(citation_mentions),
        unique_citation_count=len(unique_citations),
        errors=filter_issues(errors, enabled_checks),
        warnings=filter_issues(warnings, enabled_checks),
        matched_reference_count=len(matched_reference_indices),
    )


def crop_source_line(
    text: str, start: int, end: int, width: int = 160
) -> tuple[str, int, int]:
    if len(text) <= width:
        return text, start, end

    focus = (start + end) // 2
    left = max(0, focus - width // 2)
    right = min(len(text), left + width)
    if right - left < width:
        left = max(0, right - width)

    snippet = text[left:right]
    caret_start = start - left
    caret_end = end - left

    if left > 0 and len(snippet) >= 3:
        snippet = "..." + snippet[3:]
    if right < len(text) and len(snippet) >= 3:
        snippet = snippet[:-3] + "..."

    caret_start = max(0, caret_start)
    caret_end = max(caret_start + 1, caret_end)
    return snippet, caret_start, caret_end


def supports_color(stream: object, mode: str) -> bool:
    if mode == "always":
        return True
    if mode == "never":
        return False
    if os.getenv("NO_COLOR") is not None:
        return False
    if os.getenv("FORCE_COLOR") or os.getenv("CLICOLOR_FORCE") not in {None, "", "0"}:
        return True
    isatty = getattr(stream, "isatty", None)
    return bool(isatty and isatty())


def ansi(text: str, *codes: str, enabled: bool) -> str:
    if not enabled or not codes:
        return text
    return f"\x1b[{';'.join(codes)}m{text}\x1b[0m"


def severity_color(severity: str) -> tuple[str, ...]:
    if severity == "error":
        return ("1", "31")
    if severity == "warning":
        return ("1", "33")
    return ("1",)


def render_issue(issue: Issue, *, color: bool) -> list[str]:
    sev = ansi(issue.severity, *severity_color(issue.severity), enabled=color)
    code = ansi(issue.code, "1", enabled=color)
    lines = [f"{sev}[{code}]: {issue.message}"]

    if issue.part and issue.line and issue.column:
        arrow = ansi("-->", "1", "34", enabled=color)
        pipe = ansi("|", "34", enabled=color)
        location = f"{display_part_name(issue.part)}:{issue.line}:{issue.column}"
        lines.append(f"  {arrow} {location}")
        lines.append(f"   {pipe}")
        source_line = issue.source_line or ""
        start = max(0, issue.column - 1)
        end = max(start + 1, issue.end_column or issue.column)
        snippet, caret_start, caret_end = crop_source_line(source_line, start, end)
        line_label = str(issue.line)
        gutter = " " * len(line_label)
        line_label_colored = ansi(line_label, "34", enabled=color)
        pipe_colored = ansi("|", "34", enabled=color)
        lines.append(f"{line_label_colored} {pipe_colored} {snippet}")
        marker = " " * caret_start + "^" * max(1, caret_end - caret_start)
        if issue.label:
            marker += f" {issue.label}"
        marker = ansi(marker, *severity_color(issue.severity), enabled=color)
        gutter_colored = ansi(gutter, "34", enabled=color)
        lines.append(f"{gutter_colored} {pipe_colored} {marker}")
    elif issue.part and issue.line:
        arrow = ansi("-->", "1", "34", enabled=color)
        lines.append(f"  {arrow} {display_part_name(issue.part)}:{issue.line}")

    if issue.rule:
        rule_prefix = ansi("  = rule:", "36", enabled=color)
        lines.append(f"{rule_prefix} {issue.rule}")
    if issue.suggestion:
        help_prefix = ansi("  = help:", "32", enabled=color)
        lines.append(f"{help_prefix} {issue.suggestion}")

    return lines


def render_report(report: AnalysisReport, *, color: bool) -> str:
    errors_count = (
        ansi(str(len(report.errors)), "1", "31", enabled=color)
        if report.errors
        else str(len(report.errors))
    )
    warnings_count = (
        ansi(str(len(report.warnings)), "1", "33", enabled=color)
        if report.warnings
        else str(len(report.warnings))
    )
    lines = [
        f"{ansi('File:', '1', enabled=color)} {report.file}",
        f"{ansi('References parsed:', '1', enabled=color)} {report.reference_count}",
        f"{ansi('Main References:', '1', enabled=color)} {report.main_reference_count}",
        f"{ansi('Supporting References:', '1', enabled=color)} {report.supporting_reference_count}",
        f"{ansi('Citation occurrences parsed:', '1', enabled=color)} {report.citation_occurrence_count}",
        f"{ansi('Unique cited works parsed:', '1', enabled=color)} {report.unique_citation_count}",
        f"{ansi('Matched references:', '1', enabled=color)} {report.matched_reference_count}",
        f"{ansi('Errors:', '1', enabled=color)} {errors_count}",
        f"{ansi('Warnings:', '1', enabled=color)} {warnings_count}",
    ]

    if not report.errors and not report.warnings:
        lines.append("")
        lines.append(
            "No AGU citation/reference issues were detected by the implemented checks."
        )
        return "\n".join(lines)

    if report.errors:
        lines.append("")
        lines.append(ansi("Errors", "1", "31", enabled=color))
        lines.append(ansi("------", "31", enabled=color))
        for issue in report.errors:
            lines.extend(render_issue(issue, color=color))
            lines.append("")

    if report.warnings:
        lines.append(ansi("Warnings", "1", "33", enabled=color))
        lines.append(ansi("--------", "33", enabled=color))
        for issue in report.warnings:
            lines.extend(render_issue(issue, color=color))
            lines.append("")

    if lines and lines[-1] == "":
        lines.pop()

    return "\n".join(lines)


def write_console_text(text: str, stream_name: str = "stdout") -> None:
    stream = getattr(sys, stream_name)
    encoding = getattr(stream, "encoding", None) or "utf-8"
    data = (text + "\n").encode(encoding, errors="replace")
    buffer = getattr(stream, "buffer", None)
    if buffer is not None:
        buffer.write(data)
        buffer.flush()
        return
    stream.write(text + "\n")


def format_table(
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    *,
    color: bool,
    row_color_fn=None,
) -> list[str]:
    widths = [len(header) for header in headers]
    for row in rows:
        for index, cell in enumerate(row):
            widths[index] = max(widths[index], len(cell))

    border = "+" + "+".join("-" * (width + 2) for width in widths) + "+"

    def render_row(
        cells: Sequence[str],
        *,
        header: bool = False,
        row_values: Sequence[str] | None = None,
    ) -> str:
        rendered_cells: list[str] = []
        for index, cell in enumerate(cells):
            padded = f" {cell.ljust(widths[index])} "
            if header:
                padded = ansi(padded, "1", "34", enabled=color)
            elif row_color_fn is not None:
                padded = row_color_fn(index, cell, padded, row_values or ())
            rendered_cells.append(padded)
        return "|" + "|".join(rendered_cells) + "|"

    lines = [border, render_row(headers, header=True), border]
    for row in rows:
        lines.append(render_row(row, row_values=row))
    lines.append(border)
    return lines


def colorize_check_table_cell(
    index: int, cell: str, padded: str, row: Sequence[str]
) -> str:
    if index == 0:
        return ansi(padded, "1", enabled=True)
    if index == 1:
        return ansi(padded, *severity_color(cell), enabled=True)
    if index == 2:
        return ansi(padded, "32" if cell == "enabled" else "33", enabled=True)
    return padded


def render_check_list(*, color: bool) -> str:
    headers = ("Code", "Severity", "Default", "Description")
    rows: list[tuple[str, str, str, str]] = []
    for code in sorted(CHECK_REGISTRY):
        severity, description = CHECK_REGISTRY[code]
        default_state = "disabled" if code in DEFAULT_DISABLED_CHECKS else "enabled"
        rows.append((code, severity, default_state, description))

    lines = [ansi("Available checks", "1", enabled=color)]
    lines.extend(
        format_table(
            headers,
            rows,
            color=color,
            row_color_fn=colorize_check_table_cell if color else None,
        )
    )
    if DEFAULT_DISABLED_CHECKS:
        disabled = ", ".join(sorted(DEFAULT_DISABLED_CHECKS))
        lines.append("")
        lines.append(
            f"{ansi('Note:', '1', '36', enabled=color)} disabled by default: {disabled}"
        )
        lines.append(
            f"{ansi('Hint:', '1', '32', enabled=color)} enable one with --check CODE"
        )
    return "\n".join(lines)


def resolve_input_path(docx_arg: str | None) -> Path:
    if docx_arg:
        candidate = Path(docx_arg).expanduser().resolve()
        if not candidate.exists():
            raise FileNotFoundError(f"File not found: {candidate}")
        return candidate

    docx_files = sorted(Path.cwd().glob("*.docx"))
    if len(docx_files) == 1:
        return docx_files[0].resolve()
    if not docx_files:
        raise FileNotFoundError(
            "No .docx file was provided and none was found in the current directory."
        )
    raise FileNotFoundError(
        "Multiple .docx files were found. Please pass the target file path explicitly."
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Check whether a DOCX manuscript follows core AGU citation/reference rules.",
    )
    parser.add_argument(
        "docx_path",
        nargs="?",
        help="Path to the .docx manuscript. If omitted and exactly one .docx exists in the current directory, it will be used.",
    )
    parser.add_argument(
        "--json",
        dest="json_path",
        help="Optional path for saving the full report as JSON.",
    )
    parser.add_argument(
        "--color",
        choices=("auto", "always", "never"),
        default="auto",
        help="Colorize terminal diagnostics. Defaults to auto.",
    )
    parser.add_argument(
        "--check",
        dest="include_checks",
        action="append",
        default=[],
        metavar="CODE",
        help="Run only the specified check code. Repeat to keep multiple checks enabled.",
    )
    parser.add_argument(
        "--skip",
        dest="exclude_checks",
        action="append",
        default=[],
        metavar="CODE",
        help="Disable the specified check code. Repeat to disable multiple checks.",
    )
    parser.add_argument(
        "--list-checks",
        action="store_true",
        help="List all available warning/error check codes and exit.",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    color_enabled = supports_color(sys.stdout, args.color)

    if args.list_checks:
        write_console_text(render_check_list(color=color_enabled))
        return 0

    try:
        docx_path = resolve_input_path(args.docx_path)
        enabled_checks = resolve_enabled_checks(
            args.include_checks, args.exclude_checks
        )
        report = analyze_docx(docx_path, enabled_checks=enabled_checks)
    except FileNotFoundError as exc:
        write_console_text(str(exc), stream_name="stderr")
        return 2
    except ValueError as exc:
        write_console_text(str(exc), stream_name="stderr")
        return 2
    except zipfile.BadZipFile:
        write_console_text(
            "The input file is not a valid .docx archive.", stream_name="stderr"
        )
        return 2
    except ET.ParseError as exc:
        write_console_text(
            f"Failed to parse the .docx XML content: {exc}", stream_name="stderr"
        )
        return 2

    write_console_text(render_report(report, color=color_enabled))

    if args.json_path:
        json_path = Path(args.json_path).expanduser().resolve()
        json_path.write_text(
            json.dumps(report.to_dict(), indent=2, ensure_ascii=False), encoding="utf-8"
        )

    return 1 if report.errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
