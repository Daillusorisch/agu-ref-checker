# AGU DOCX Reference Checker

AGU DOCX Reference Checker is a single-file Python script for checking whether a `.docx` manuscript follows core AGU citation and reference expectations.

The project is intended to be easy to distribute and reuse:

- Single-file script: `agu_ref_checker.py`
- Standard-library only: no third-party Python dependencies
- Direct CLI usage: run it with any normal Python 3 interpreter

## Quick start

Run against a specific manuscript:

```bash
python agu_ref_checker.py paper.docx
```

If the current directory contains exactly one `.docx` file, the path is optional:

```bash
python agu_ref_checker.py
```

Save the full report as JSON:

```bash
python agu_ref_checker.py paper.docx --json report.json
```

Force colored diagnostics in the terminal:

```bash
python agu_ref_checker.py paper.docx --color always
```

List all warning/error check codes:

```bash
python agu_ref_checker.py --list-checks
```

Disable or enable specific checks:

```bash
python agu_ref_checker.py paper.docx --skip MISSING_DOI --skip REFERENCE_TITLE_CASE
python agu_ref_checker.py paper.docx --check MISSING_REFERENCE_ENTRY --check UNCITED_REFERENCE
python agu_ref_checker.py paper.docx --check REFERENCE_TITLE_CASE
```

## What it checks

- Missing reference entries for cited works
- Reference entries in the main `References` section that are never cited in the manuscript
- Missing or malformed `References` section
- Reference ordering against AGU-style alphabetical sorting
- Common AGU style issues in citations and references, including:
  - parenthetical citations using `and` instead of `&`
  - missing comma before the year in author-year citations
  - narrative citations using `&` instead of `and`
  - multiple parenthetical citations without semicolons
  - reference entries using `and` instead of `&`
  - likely non-sentence-case article titles
  - likely abbreviated journal titles
  - missing DOI or URL
  - references marked as `submitted`, `under review`, `in press`, `personal communication`, or `unpublished`

## Project layout

```text
agu_ref_checker.py
README.md
```

The script can be copied and used on its own; the README is only supplemental documentation.

## Notes and limits

- The checker parses the `.docx` archive directly and ignores deleted tracked-change text.
- It is designed for AGU-style author-date manuscripts, not numeric citation styles.
- A `References From the Supporting Information` section is parsed separately from the main `References` list. Those supporting-information entries are checked for format/order, but they are not required to be cited in the manuscript body.
- Figure and table captions placed after the reference sections are still scanned for in-text citations, which matches common AGU manuscript layout.
- Diagnostics include logical `line:column` positions, the extracted source line, and a fix suggestion. These line numbers are based on the text extracted from the `.docx`, not Word's rendered page layout.
- Terminal colors support `--color auto|always|never`; the default is `auto`.
- Individual checks can be enabled with `--check CODE` or disabled with `--skip CODE`.
- `REFERENCE_TITLE_CASE` is disabled by default. Use `--check REFERENCE_TITLE_CASE` if you want to enforce it explicitly.
- Some formatting checks are heuristic rather than full bibliographic parsing, so the tool is best used as a screening pass before manual review.
