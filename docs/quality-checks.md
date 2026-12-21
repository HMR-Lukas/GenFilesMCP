# Document checks and page previews

Ask Open WebUI to check a file and show its page preview. The optional check adds a report and a PNG upload. Use `inspect_document` to review an existing file without editing it.

> Create a coffee menu with a three-column table of 35 items, repeated headers and prices in euros. Return DOCX and PDF, check the exported result and show the page preview. Mention any font substitutions or rows that need review.

## Word pagination

For new reports generated with `generate_word_structured`, set `quality_check=true`. The default `repair_layout=true` permits one additional render. Set `repair_layout=false` for inspection alone.

For eligible documents of 2 to 12 pages, `body_fill_percent` records how far visible content reaches down each text area, excluding the top and bottom margins. A last page at or below 25% or an earlier page below 60% triggers a trial. It may reduce automatic paragraph spacing, table cell spacing or large automatically sized inline pictures. Font sizes and the text stay unchanged.

The server checks the trial PDF against its Word source and compares the results with the first render. It keeps the original when the page balance fails to improve, warnings appear or content checks regress. When a trial is considered, `quality.layout_adjustment` records its outcome. Both download links and the preview use the same selected revision.

This pass skips uploaded documents, templates, explicit page breaks, separate covers, watermarks, multiple sections, columns and tables of contents. It does not repair arbitrary coordinates or guarantee that another Word renderer will paginate identically.

## During generation or export

Set `quality_check` to `true` inside `body` for `generate_word_structured`, `generate_excel`, `generate_powerpoint`, `edit_powerpoint` or `edit_docx`. For `export_pdf`, pass it alongside `file_id` and `file_name`. The default is off.

For PPTX files, see the [slide geometry checks and limitations](powerpoint.md#quality-checks).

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

Omit `preview_page` for an overview of up to six pages, or up to twelve for Excel. Set it to a one-based page number for a larger image of that page. The tool returns the report directly. Use `preview.markdown` to display the image or `preview.url` to link it. The preview is stored as a separate Open WebUI upload with processing disabled. It contains document content and stays in the account until removed.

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
- With a PPTX source the local Microsoft Open XML SDK checks the Office 2019 schema. Read `schema.status` separately from PDF quality. `invalid` adds `office_schema_invalid`, while `unavailable` marks the check as unverified. A valid package may still render differently on another computer.
- Presentations use slide count, shape geometry and PDF word positions. Unique words can reveal overflow and overlapping text. Review intentional layering, charts, image crops and reading order manually. The overview shows up to six slides, while the full check rasterizes up to 60.
- With quality checks enabled, `generate_powerpoint` tries up to three verified corrections for layout, font size and contrast unless `repair_layout=false`. Existing presentations require explicit opt-in via `edit_powerpoint`. Each accepted render must reduce warnings without introducing new ones or losing previously detected words on any slide.
- Warnings include text close to a physical page edge and nearly white rasterized pages.

## Excel quality checks

> Create an Excel sales report with a dashboard. Check the rendered result, show the preview and list any corrections and outstanding warnings by worksheet.

Use `quality_check=true` when generating a workbook, exporting a PDF or saving an approved Excel edit. Use `inspect_document` for an existing upload. The check is optional. Its report includes the following fields.

| Field | Meaning |
| --- | --- |
| `sheets` | Sheet names, visibility, mapped PDF pages, counts of formulas and stored results, compared and potentially missing cells, charts and warnings |
| `rasterized_pages` | Pages rendered for blank-page detection, normally the first 60 or the specific page requested |
| `preview_pages` | Pages shown in the PNG. The overview prioritizes the first page of each identified worksheet, up to 12. |
| `layout_adjustment` | Whether the second render improved the result and which column widths changed, when a retry was attempted |

PDF bookmarks identify sheet boundaries. Missing mappings are reported as unverified. Hidden sheets are excluded from PDF matching. The source checks include stored Excel errors, broken formula references and missing formula results. The PDF checks look for overflow markers such as `###` and compare normalized text, simple numeric formats, currencies, percentages, dates and stored formula results within each mapped sheet. A cell warning points to the expected source address. Repeated values, locale differences, print areas and wrapping can obscure the match. The check cannot establish exact cell positions or independently prove a formula is correct.

The additional row check matches unique leading text or date labels to single PDF lines and compares numeric fields in column order. Each sheet reports the number of values checked in `row_values_checked`. A `pdf_row_value_mismatch` warning identifies the expected cell and PDF page even when all values appear elsewhere. Repeated keys and uncertain line matches are marked `ambiguous_pdf_rows`. Review those rows visually.

For supported charts the report flags missing titles in the PDF, missing or empty data series, invalid anchor sizes and possible overlaps. Geometry is approximate. Up to 12 charts and eight series per chart are checked per worksheet. Confirm the final appearance visually. The source checks use the [workbook comparison limits](excel.md#edit-a-copy). Unsupported workbooks still receive PDF checks when possible.

For **new workbooks only**, the generator may try a wider column when a value is missing from the PDF. This can exceed a requested width, up to 100. It skips merged cells and sheets with drawings. The candidate must preserve cell contents and formats, reduce missing text and warnings, and retain coverage. Otherwise the original XLSX, PDF and preview are used. Existing uploads and approved edits are never automatically resized.

## Operating limits

The supplied Docker image includes Poppler and LibreOffice. The same network restriction applies to both. Standalone installations need `poppler-utils` on PATH. The tool checks the first 60 pages and up to 50 top-level Word tables. When the page limit is exceeded, the source comparison is skipped to avoid reporting unchecked pages as missing text. PDF analysis is serialized with a 15-second admission timeout, a 45-second subprocess budget and a 12 MiB text-output limit. The [standard file limits](safe-operation.md) also apply.
