"""Check whether a DOCX contains Word tracked-change elements."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
CHANGE_LOCAL_NAMES = {
    "ins",
    "del",
    "moveFrom",
    "moveTo",
    "rPrChange",
    "pPrChange",
    "tblPrChange",
    "tcPrChange",
    "trPrChange",
    "sectPrChange",
}
WORD_XML_PREFIX = "word/"


def local_name(tag: str) -> str:
    if tag.startswith("{"):
        return tag.rsplit("}", 1)[1]
    return tag


def count_changes(docx: Path) -> Counter:
    counts: Counter = Counter()
    with zipfile.ZipFile(docx) as zf:
        for name in zf.namelist():
            if not name.startswith(WORD_XML_PREFIX) or not name.endswith(".xml"):
                continue
            root = ET.fromstring(zf.read(name))
            for node in root.iter():
                name_only = local_name(node.tag)
                if node.tag.startswith(W_NS) and name_only in CHANGE_LOCAL_NAMES:
                    counts[name_only] += 1
    return counts


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Check tracked changes in a DOCX file.")
    parser.add_argument("--docx", required=True, help="DOCX file to inspect.")
    parser.add_argument("--expect", choices=("present", "absent"), required=True)
    parser.add_argument("--json", action="store_true", help="Emit machine-readable JSON.")
    args = parser.parse_args(argv)

    docx = Path(args.docx).expanduser().resolve()
    if not docx.exists():
        print(f"File not found: {docx}", file=sys.stderr)
        return 2

    try:
        counts = count_changes(docx)
    except Exception as exc:
        print(f"check_tracked_changes failed: {exc}", file=sys.stderr)
        return 2

    total = sum(counts.values())
    has_changes = total > 0
    ok = has_changes if args.expect == "present" else not has_changes
    result = {
        "docx": str(docx),
        "expect": args.expect,
        "ok": ok,
        "total_changes": total,
        "counts": dict(counts),
    }

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"tracked changes: {total}")
        for key, value in sorted(counts.items()):
            print(f"- {key}: {value}")
        print("OK" if ok else f"FAILED: expected tracked changes {args.expect}.")

    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
