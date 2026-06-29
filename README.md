# docx-contract-redliner

A Codex skill for producing clean and redline Microsoft Word legal contract deliverables.

It is designed for formal DOCX contract workflows where the clean document is the signing copy and the redline document is a review aid. The workflow is especially useful for bilingual English/Korean contracts where every legal or commercial change must be synchronized across both language sections.

## What This Skill Does

- Builds a contract modification matrix before editing.
- Produces a clean DOCX that can be signed.
- Produces a redline DOCX by comparing original vs clean.
- Prefers Microsoft Word native Compare over hand-authored OOXML tracked changes.
- Supports bilingual English/Korean clause and keyword QA.
- Checks that redline files contain tracked changes and clean files do not.
- Exports DOCX to PDF through Word for layout QA.
- Cleans temporary `_tmp/` and `_work/` artifacts after delivery.

## Recommended Workflow

```text
original contract + change request
  -> clean DOCX
  -> Word Compare / Python-Redlines
  -> redline DOCX
  -> PDF/layout QA
  -> cleanup
```

The central rule is: edit the clean document first, then generate the redline by comparison. Avoid direct OOXML tracked-change authoring unless every safer path fails.

## Installation

Copy this folder into your Codex skills directory:

```powershell
Copy-Item -Recurse .\docx-contract-redliner "$env:USERPROFILE\.codex\skills\docx-contract-redliner"
```

Or clone directly:

```powershell
git clone https://github.com/weyoung-ray/docx-contract-redliner.git "$env:USERPROFILE\.codex\skills\docx-contract-redliner"
```

Restart Codex after installing so the skill metadata is reloaded.

## Usage

Invoke explicitly:

```text
Use $docx-contract-redliner to produce clean and redline DOCX versions of this bilingual contract.
```

Typical prompts:

```text
Use $docx-contract-redliner to apply these term-sheet changes to the English/Korean distribution agreement and produce clean and redline DOCX files.
```

```text
Use $docx-contract-redliner to verify that the clean DOCX has no tracked changes and the redline DOCX has tracked changes.
```

## Bundled Scripts

| Script | Purpose |
| --- | --- |
| `scripts/word_compare.py` | Uses Microsoft Word COM automation to compare original vs clean DOCX and save a tracked-changes redline. |
| `scripts/word_export_pdf.py` | Uses Microsoft Word COM automation to export DOCX to PDF for layout QA. |
| `scripts/check_docx_terms.py` | Checks required terms or matrix keywords in DOCX XML text. |
| `scripts/check_tracked_changes.py` | Checks whether a DOCX contains Word tracked-change XML elements. |
| `scripts/cleanup_contract_workspace.ps1` | Removes temporary contract-editing artifacts from `_tmp/` and `_work/`. |

## Requirements

Core checks use Python standard library only.

For Microsoft Word automation:

- Windows
- Microsoft Word desktop app
- Python package `pywin32`

Install `pywin32` if needed:

```powershell
python -m pip install pywin32
```

If Microsoft Word is unavailable, use a fallback redline tool such as [Python-Redlines](https://github.com/JSv4/Python-Redlines). Adeu can also be considered for more advanced LLM-assisted DOCX tracked-change workflows.

## QA Examples

```powershell
python scripts/check_tracked_changes.py --docx ".\Agreement_clean.docx" --expect absent
python scripts/check_tracked_changes.py --docx ".\Agreement_redline.docx" --expect present
python scripts/check_docx_terms.py --docx ".\Agreement_clean.docx" --must-contain "Payment Terms" --must-contain "net 30"
powershell -ExecutionPolicy Bypass -File scripts/cleanup_contract_workspace.ps1 -Root . -DryRun
```

## Security And Confidentiality

This repository contains only generic workflow instructions and utility scripts. Do not commit client contracts, term sheets, legal reviews, exported PDFs, rendered page images, temporary Word files, or other confidential materials.

## License

MIT License. See [LICENSE](LICENSE).
