# Preview Word changes and compare versions

## Try it in Open WebUI

> In the attached menu, change only the price of tea from 3.90 to 4.50. Show me the old and new values and how many other cells were checked. Wait for my approval before creating a copy.

> Apply the previewed change. Return the revised Word document and PDF with a quality check.

> Compare the two attached DOCX versions. List each changed price with its original and revised value. Mention any changes to styles, headers or images separately.

## Preview and apply

Call `list_docx_elements` on the source upload. Copy the file ID, original zero-based paragraph index or cell address, and `source_version` (SHA-256 of the file). Use that version as `expected_version` in the following `edit_docx` body.

```json
{
  "file_id": "original-upload-id",
  "file_name": "Menu.docx",
  "preview_only": true,
  "edits": [
    {"cell": {"table": 0, "row": 1, "column": 1}, "find": "3.90", "text": "4.50"}
  ]
}
```

A text preview checks the proposed in-memory copy and returns `comparison` and `preview_id`. No Office file is uploaded. Setting `quality_check: true` also renders the proposed document and uploads a separate PNG preview to Open WebUI. See [quality checks](quality-checks.md).

After approval call `edit_docx` with the original file ID, the same edits, `preview_only: false` and the returned `preview_id`. You can change `output_format` and `quality_check` at this point. A changed input or edit plan invalidates the preview. Fetch the current document and review a new plan if that happens. A preview fingerprint checks consistency. It cannot prove human approval.

Direct editing remains available. Without either `expected_version` or `preview_id`, the server cannot detect that the source has changed since your last read. A new upload with another file ID is a separate document. The server cannot discover a newer file from its filename.

The server checks the saved copy before upload. For ordinary edits it reconstructs the intended text, verifies unchanged paragraphs and cells against their original XML, and compares package parts outside the main document. A failed check cancels publication. `unchanged_cells_checked` counts the protected cells. For a structural edit, the selected table is checked against the expected cell text matrix separately. The source upload is never overwritten.

## Structural edits

Use one `table_edit` instead of `edits` in the body. After each operation use the resulting copy and read its indices again. Examples below show the value of `table_edit`.

| Operation | Example |
| --- | --- |
| Insert a row | `{"action":"insert_row","table":0,"row":2,"values":["Coffee","4.20"]}` |
| Delete a row | `{"action":"delete_row","table":0,"row":2}` |
| Insert a column | `{"action":"insert_column","table":0,"column":1,"values":["Size","Small","Large"]}` |
| Delete a column | `{"action":"delete_column","table":0,"column":1}` |
| Merge adjacent cells in one row | `{"action":"merge_cells","table":0,"row":1,"column":0,"end_column":1}` |
| Merge vertically | `{"action":"merge_cells","table":0,"row":1,"column":0,"end_row":2}` |
| Split a simple horizontal or vertical merge | `{"action":"split_cell","table":0,"row":1,"column":0}` |
| Keep rows together across pages | `{"action":"repair_page_breaks","table":0}` |

Insertion happens before the specified position. Use the current row or column count to append. Values must include every new cell in order. Omitting values creates empty cells. Column operations redistribute widths proportionally within the existing table width. Splitting retains the merged text in the first cell and leaves the other cells empty.

Use regular top-level tables. Use the top cell to split a vertical merge. Skipped cells, protected objects in removed cells and some irregular grids are unsupported. Split vertical merges before changing the grid and horizontal merges before changing columns. The final row or column cannot be deleted. Column resizing may appear as formatting changes in the report.

The optional page-break repair sets the Word row property that keeps cells together. The server renders the revised document and checks its contents before releasing it. Missing values, ambiguous rows in the selected table or layout warnings block publication. Possible font substitutions are reported separately. An oversized row may still require manual adjustment. No price or wording is inferred from PDF output.

## Compare two existing files

Call `compare_docx` with `original_id` and `revised_id`. The tool reads both files without uploading a result. It reports fingerprints, changes to body paragraphs and cells, and changed package parts such as headers, styles or images. It does not create Word Track Changes revisions.

Tables are paired by order. When counts match, positions are compared directly. Otherwise text is used to align insertions and deletions. Repeated content or moved tables can make alignment ambiguous. Formatting and XML metadata differences are grouped as `format_or_markup`. The response shows at most 60 changes, 500 characters per text excerpt and 40 changed package part names. Check `truncated`, `text_truncated` and the totals before concluding that every difference is visible.
