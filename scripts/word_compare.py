"""Create a Word tracked-changes redline by comparing two DOCX files.

Requires Microsoft Word on Windows and pywin32.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path


WD_FORMAT_XML_DOCUMENT = 16
WD_COMPARE_TARGET_NEW = 2
WD_ORIGINAL_DOCUMENT_FORMAT = 1


def resolve_docx(path: str) -> Path:
    resolved = Path(path).expanduser().resolve()
    if not resolved.exists():
        raise FileNotFoundError(f"File not found: {resolved}")
    if resolved.suffix.lower() != ".docx":
        raise ValueError(f"Expected a .docx file: {resolved}")
    return resolved


def compare_documents(original: Path, modified: Path, output: Path, visible: bool = False) -> None:
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("pywin32 is required: pip install pywin32") from exc

    output.parent.mkdir(parents=True, exist_ok=True)
    pythoncom.CoInitialize()
    word = None
    original_doc = None
    modified_doc = None
    compared_doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = bool(visible)
        word.DisplayAlerts = 0

        original_doc = word.Documents.Open(str(original), ReadOnly=True, AddToRecentFiles=False)
        modified_doc = word.Documents.Open(str(modified), ReadOnly=True, AddToRecentFiles=False)

        compared_doc = word.CompareDocuments(
            OriginalDocument=original_doc,
            RevisedDocument=modified_doc,
            Destination=WD_COMPARE_TARGET_NEW,
            Granularity=0,
            CompareFormatting=True,
            CompareCaseChanges=True,
            CompareWhitespace=True,
            CompareTables=True,
            CompareHeaders=True,
            CompareFootnotes=True,
            CompareTextboxes=True,
            CompareFields=True,
            CompareComments=True,
            CompareMoves=True,
            RevisedAuthor="Codex",
            IgnoreAllComparisonWarnings=False,
        )
        compared_doc.TrackRevisions = True
        compared_doc.ShowRevisions = True
        compared_doc.SaveAs2(str(output), FileFormat=WD_FORMAT_XML_DOCUMENT)
    finally:
        for doc in (compared_doc, modified_doc, original_doc):
            if doc is not None:
                try:
                    doc.Close(SaveChanges=False)
                except Exception:
                    pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Create a DOCX redline using Microsoft Word Compare.")
    parser.add_argument("--original", required=True, help="Original/source DOCX.")
    parser.add_argument("--modified", required=True, help="Modified clean DOCX.")
    parser.add_argument("--output", required=True, help="Output redline DOCX.")
    parser.add_argument("--visible", action="store_true", help="Show Word while comparing.")
    args = parser.parse_args(argv)

    try:
        original = resolve_docx(args.original)
        modified = resolve_docx(args.modified)
        output = Path(args.output).expanduser().resolve()
        if output.suffix.lower() != ".docx":
            raise ValueError("Output must end with .docx")
        compare_documents(original, modified, output, args.visible)
    except Exception as exc:
        print(f"word_compare failed: {exc}", file=sys.stderr)
        return 1

    print(f"Created redline: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
