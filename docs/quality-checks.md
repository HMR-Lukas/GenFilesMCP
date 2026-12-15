# Document checks and page previews

Ask Open WebUI to check a file and show its page preview. The check is optional. It adds a report and a PNG upload. It leaves the document contents unchanged.

> Create a coffee menu with a three-column table of 35 items, repeated headers and prices in euros. Return DOCX and PDF, check the exported result and show the page preview. Mention any font substitutions or rows that need review.

## During generation or export

Set `quality_check` to `true` inside `body` for `generate_word_structured`, `generate_excel`, `generate_powerpoint` or `edit_docx`. For `export_pdf`, pass it alongside `file_id` and `file_name`. The default is off.

```json
{
  "body": {
    "file_name": "Menu",
    "output_format": "both",
    "quality_check": true,
    "document_elements": [
      {"header": {"level": 1, "text": "Menu"}},
      {"table": {"table_headers": ["Item", "Price"], "table_rows": [["Tea", "3.90"], ["Coffee", "4.20"]], "repeat_header": true}}
    ]
  }
}
```

The check uses the PDF bytes produced for export. With `original`, the PDF stays temporary. The response retains the original download fields and adds `quality`. An unavailable check does not prevent delivery of an otherwise valid document. Check every requested download result separately.

## Check existing files

Call `inspect_document` with Open WebUI file IDs from `chat_context` or prior download links. For an Office file the tool creates a temporary PDF unless you supply a matching PDF. For a PDF alone the tool can inspect page geometry, fonts and extracted text availability. It has no reference for verifying missing content.

```json
{
  "file_id": "office-file-id",
  "file_name": "Menu.docx",
  "compare_pdf_id": "pdf-file-id",
  "preview_page": 2
}
```

Omit `preview_page` for an overview of up to six pages. Set it to a one-based page number for a larger image of that page. Page selection changes only the preview. The tool returns the report directly. Use `preview.markdown` to display the image or `preview.url` to link it. The preview is stored as a separate Open WebUI upload with processing disabled. It contains document content and stays in the account until removed.

## Reading the report

| Status | Meaning |
| --- | --- |
| `no_issues_detected` | The implemented checks found no warnings. |
| `review` | Inspect warnings and any unverified items. |
| `partial` | Some checks could not be completed. |
| `unavailable` | The optional render or check failed during publication. |

- Page numbers start at one. Table indices start at zero. Row zero is treated as the header. Each reported row number refers to the source table.
- The report compares normalized word and number counts. Missing tokens can arise from hyphenation, numeric formatting, hidden text or clipping. Identical counts cannot prove that every value is in the right place.
- For top-level Word tables, a unique word or identifier in the first cell locates a row. The check looks for the other cells on the same page. For a single number in the last column it also checks whether the number appears to the right at a similar height. Repeated keys can be ambiguous. A repeated header check looks for its words on each page with identified rows.
- The font comparison uses explicit Word body fonts and PowerPoint run fonts where available. A missing PDF font name can indicate substitution, including metric-compatible alternatives. Theme fonts, glyph coverage and Excel font inheritance are outside this check.
- Spreadsheet checks compare ordinary cell text and simple numbers. Formulas, special formats and cell positions need manual verification. Presentations use slide text and slide count. Charts, OCR, object overlap, page order and pixel-level parity with Microsoft Office require visual review.
- Warnings include text close to a physical page edge and nearly white preview pages. Blank-page detection covers the rendered preview pages only. The tool does not automatically correct or publish a revised version.

## Operating limits

The supplied Docker image includes Poppler and LibreOffice. The same network restriction applies to both. Standalone installations need `poppler-utils` on PATH. The tool checks the first 60 pages and up to 50 top-level Word tables. When the page limit is exceeded, the source comparison is skipped to avoid reporting unchecked pages as missing text. PDF analysis is serialized with a 15-second admission timeout, a 45-second subprocess budget and a 12 MiB text-output limit. The [standard file limits](safe-operation.md) also apply.
