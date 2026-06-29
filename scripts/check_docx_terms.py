"""Check that required terms appear in a DOCX file.

The matrix format is a JSON array of objects. Recognized fields:
id, terms, english_terms, korean_terms, required_terms,
requires_table, requires_schedule.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


WORD_PART_RE = re.compile(
    r"^word/(document|header\d+|footer\d+|footnotes|endnotes|comments|textboxes|glossary/document)\.xml$"
)
TEXT_TAGS = {
    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t",
    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}delText",
    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instrText",
}
TABLE_TAG = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tbl"


def normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip().casefold()


def iter_word_xml(docx: Path):
    with zipfile.ZipFile(docx) as zf:
        for name in zf.namelist():
            if WORD_PART_RE.match(name):
                yield name, zf.read(name)


def extract_text_and_table_count(docx: Path) -> tuple[str, int]:
    chunks: list[str] = []
    table_count = 0
    for _name, payload in iter_word_xml(docx):
        root = ET.fromstring(payload)
        table_count += sum(1 for node in root.iter() if node.tag == TABLE_TAG)
        for node in root.iter():
            if node.tag in TEXT_TAGS and node.text:
                chunks.append(node.text)
    return " ".join(chunks), table_count


def load_matrix(path: Path) -> list[dict]:
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, list):
        raise ValueError("Matrix JSON must be an array of objects.")
    for row in data:
        if not isinstance(row, dict):
            raise ValueError("Each matrix row must be an object.")
    return data


def row_terms(row: dict) -> list[str]:
    terms: list[str] = []
    for key in ("terms", "required_terms", "english_terms", "korean_terms"):
        value = row.get(key, [])
        if isinstance(value, str):
            terms.append(value)
        elif isinstance(value, list):
            terms.extend(str(item) for item in value)
    return [term for term in terms if term]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Check required terms in a DOCX file.")
    parser.add_argument("--docx", required=True, help="DOCX file to inspect.")
    parser.add_argument("--must-contain", action="append", default=[], help="Required term. Repeat as needed.")
    parser.add_argument("--matrix", help="JSON matrix with term fields to check.")
    parser.add_argument("--min-tables", type=int, default=None, help="Minimum expected table count.")
    parser.add_argument("--json", action="store_true", help="Emit machine-readable JSON.")
    args = parser.parse_args(argv)

    docx = Path(args.docx).expanduser().resolve()
    if not docx.exists():
        print(f"File not found: {docx}", file=sys.stderr)
        return 2

    matrix_rows: list[dict] = []
    required_terms = list(args.must_contain)
    try:
        if args.matrix:
            matrix_rows = load_matrix(Path(args.matrix).expanduser().resolve())
            for row in matrix_rows:
                required_terms.extend(row_terms(row))
        text, table_count = extract_text_and_table_count(docx)
    except Exception as exc:
        print(f"check_docx_terms failed: {exc}", file=sys.stderr)
        return 2

    normalized_text = normalize(text)
    missing = [term for term in required_terms if normalize(term) not in normalized_text]
    table_ok = args.min_tables is None or table_count >= args.min_tables

    matrix_table_warnings = [
        row.get("id", "<unnamed>")
        for row in matrix_rows
        if row.get("requires_table") is True and table_count == 0
    ]
    ok = not missing and table_ok and not matrix_table_warnings
    result = {
        "docx": str(docx),
        "ok": ok,
        "missing_terms": missing,
        "table_count": table_count,
        "min_tables": args.min_tables,
        "matrix_table_warnings": matrix_table_warnings,
    }

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        if missing:
            print("Missing terms:")
            for term in missing:
                print(f"- {term}")
        if not table_ok:
            print(f"Expected at least {args.min_tables} tables; found {table_count}.")
        if matrix_table_warnings:
            print("Matrix rows require tables, but no tables were found:")
            for row_id in matrix_table_warnings:
                print(f"- {row_id}")
        if ok:
            print(f"OK: all required terms found; table count = {table_count}.")

    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
