"""Export DOCX to PDF with Microsoft Word COM automation."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path


WD_EXPORT_FORMAT_PDF = 17


def export_pdf(docx: Path, pdf: Path, visible: bool = False) -> None:
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("pywin32 is required: pip install pywin32") from exc

    pdf.parent.mkdir(parents=True, exist_ok=True)
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = bool(visible)
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx), ReadOnly=True, AddToRecentFiles=False)
        doc.ExportAsFixedFormat(str(pdf), WD_EXPORT_FORMAT_PDF)
    finally:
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
    parser = argparse.ArgumentParser(description="Export a DOCX file to PDF using Microsoft Word.")
    parser.add_argument("--docx", required=True, help="Input DOCX.")
    parser.add_argument("--pdf", required=True, help="Output PDF.")
    parser.add_argument("--visible", action="store_true", help="Show Word while exporting.")
    args = parser.parse_args(argv)

    try:
        docx = Path(args.docx).expanduser().resolve()
        pdf = Path(args.pdf).expanduser().resolve()
        if not docx.exists():
            raise FileNotFoundError(f"File not found: {docx}")
        if docx.suffix.lower() != ".docx":
            raise ValueError("Input must end with .docx")
        if pdf.suffix.lower() != ".pdf":
            raise ValueError("Output must end with .pdf")
        export_pdf(docx, pdf, args.visible)
    except Exception as exc:
        print(f"word_export_pdf failed: {exc}", file=sys.stderr)
        return 1

    print(f"Created PDF: {pdf}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
