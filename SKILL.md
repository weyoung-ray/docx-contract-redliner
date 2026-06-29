---
name: docx-contract-redliner
description: Create clean and redline Microsoft Word legal contract deliverables from DOCX originals and change requests. Use for legal contract DOCX editing, bilingual English/Korean clause synchronization, amendment matrices, Word tracked changes redlines, Word Compare automation, Python-Redlines fallback, document layout QA, signature-page checks, and cleanup of intermediate contract workspace files.
---

# DOCX Contract Redliner

Use this skill for formal legal-contract DOCX work where the deliverables are:

1. A clean DOCX that can be signed.
2. A redline DOCX with tracked changes for review.
3. Optional QA artifacts, kept temporary unless the user asks to retain them.

Default principle: build the clean version first, then generate the redline by comparing original vs clean. Do not hand-author OOXML tracked changes unless every safer route fails.

## Workflow

1. **Scan inputs**
   - Locate original DOCX files, clean drafts, redline drafts, change-request files, risk-review notes, PDFs, HTML/Markdown term sheets, and existing schedules.
   - Create `_work/` or `_tmp/` for generated PDFs, PNGs, profiles, logs, extracted text, and script output.
   - Keep source files and final deliverables outside temporary folders.

2. **Build a modification matrix**
   - Before editing, map every commercial or legal change to:
     - English clause or definition.
     - Korean clause or definition.
     - Schedule/addendum impact.
     - Table impact.
     - Related definitions, term length, amounts, payment terms, exceptions, notices, governing-law text, and signature blocks.
   - If requirements are unclear, infer conservatively from source materials and call out assumptions.
   - Use `references/modification-matrix-template.md` when a structured matrix is useful.

3. **Produce the clean DOCX**
   - Treat the clean DOCX as the controlling deliverable.
   - Preserve original styles, numbering, tables, headers, footers, footnotes, cross references, page breaks, and signature areas when possible.
   - Apply bilingual changes in pairs. For English/Korean contracts, never mark an item complete until both language sections and shared definitions/tables are checked.
   - Use the existing `documents` skill for DOCX editing, accepting/rejecting revisions, and rendering when those capabilities are needed.

4. **Produce the redline DOCX**
   - Preferred: Microsoft Word native Compare through `scripts/word_compare.py`.
   - Fallback: Python-Redlines (`redlines`/Python-Redlines) if Word COM is unavailable and the environment can install/use it.
   - Advanced: Adeu for LLM-assisted DOCX tracked-change workflows when the task justifies the setup cost.
   - Last resort: direct OOXML tracked-change editing. If used, keep the edit scope narrow and validate aggressively.

5. **Validate**
   - Run lightweight checks first:
     - Required English and Korean terms exist.
     - Each matrix row has matching English/Korean coverage.
     - Tables and schedules expected by the matrix still exist.
     - Redline DOCX contains tracked changes.
     - Clean DOCX contains no tracked changes.
     - Signature page is not split awkwardly.
     - Page count and key table count did not unexpectedly change.
   - Export PDFs with Word when layout risk matters, using `scripts/word_export_pdf.py`.
   - Full-page PNG rendering is optional; use it for signature pages, dense tables, or after large formatting edits.

6. **Clean up**
   - Remove temporary PDFs, PNGs, extracted XML/text, logs, LibreOffice profiles, scratch scripts, and `_tmp/`/`_work/` content unless the user asked to keep them.
   - Final folder should normally retain only:
     - Original contract DOCX.
     - Clean DOCX.
     - Redline DOCX.
     - Necessary reference materials.

## Bundled Scripts

- `scripts/word_compare.py`
  - Windows Microsoft Word COM automation.
  - Inputs: original DOCX, modified clean DOCX, output redline DOCX.
  - Use first when Word is installed because reviewers usually inspect redlines in Word.

- `scripts/word_export_pdf.py`
  - Exports DOCX to PDF using Microsoft Word.
  - Use for layout QA, especially signature pages and tables.

- `scripts/check_docx_terms.py`
  - Extracts DOCX text from Word XML parts and checks required terms.
  - Accepts repeated `--must-contain` values or a JSON matrix.

- `scripts/check_tracked_changes.py`
  - Checks whether DOCX XML contains Word tracked-change elements.
  - Use `--expect present` for redlines and `--expect absent` for clean files.

- `scripts/cleanup_contract_workspace.ps1`
  - Removes common contract-editing intermediate files from `_tmp/` and `_work/`.
  - Run with `-DryRun` first when the folder has user-created files.

## Redline Decision Order

1. Word Compare via COM.
2. Python-Redlines with two DOCX inputs and one tracked-change DOCX output.
3. Adeu for complex LLM DOCX tracked-change workflows.
4. Low-level OOXML tracked changes only as a constrained fallback.

When Word Compare succeeds, do not manually rewrite the redline. Make corrections in the clean DOCX, then regenerate the redline.

## QA Commands

Example:

```powershell
python scripts/check_tracked_changes.py --docx ".\Agreement_clean.docx" --expect absent
python scripts/check_tracked_changes.py --docx ".\Agreement_redline.docx" --expect present
python scripts/check_docx_terms.py --docx ".\Agreement_clean.docx" --must-contain "Effective Date" --must-contain "Payment Terms"
powershell -ExecutionPolicy Bypass -File scripts/cleanup_contract_workspace.ps1 -Root . -DryRun
```

For bilingual term checks, prefer a matrix JSON:

```json
[
  {
    "id": "payment-term",
    "english_terms": ["Payment Terms", "net 30"],
    "korean_terms": ["net 30"],
    "requires_table": true,
    "requires_schedule": false
  }
]
```

Then run:

```powershell
python scripts/check_docx_terms.py --docx ".\Agreement_clean.docx" --matrix ".\_work\matrix.json"
```

## Completion Criteria

Before final response, verify or explicitly state why you could not verify:

- Clean DOCX opens and has no tracked changes.
- Redline DOCX opens and has tracked changes.
- English/Korean clauses listed in the modification matrix were both updated.
- Expected tables, schedules, and signature areas remain present.
- Temporary files were cleaned or left only when useful to the user.
