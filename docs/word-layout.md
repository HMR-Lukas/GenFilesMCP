# Design Word documents

Enable `generate_word_structured` and refresh the GenFiles connection in Open WebUI. Ask for the layout in ordinary language, or use the [complete example request](../example/word/word-layout.json) as the tool's `body`.

> Create an A4 price list for five coffees without a cover. Use the editorial preset, dark brown headings, a right-aligned price column, alternating cream rows and a numbered footer. Highlight the lowest price in bold. Give me the editable Word file and the PDF.

## Reports with editable charts

New documents without a preset or design reference use `report`. The [complete coffee report](../example/word/report.json) includes a chart, a price table and a short takeaway. Pass the JSON as the body of `generate_word_structured`. Use `layout.preset="classic"` for the previous appearance.

- Paragraphs support `role` values `body`, `lead`, `quote` and `note`. These create reusable Word paragraph styles. Explicit formatting has priority.
- Tables infer widths and right-align numeric columns. Set `column_weights`, `column_alignments` or `repeat_header` to override these choices.
- Images accept `alt_text`. To crop without stretching, use `fit="cover"` and specify `height_cm` and optionally `width_cm`. The default `contain` preserves the full image. See [side-by-side placement](usage.md#place-an-image-beside-text).
- Charts include their data as a local XLSX workbook. Use Word's Edit Data command to change the values. The title and caption are separate Word paragraphs.
- For a PDF comparison, `quality_check=true` checks whether cached category labels appear in extracted PDF text. The check cannot verify chart geometry or numeric accuracy. Inspect the preview for crowded labels.

```json
{"chart":{"kind":"line","title":"Orders per month","categories":["Jan","Feb","Mar"],
 "series":[{"name":"Online","values":[45,49,61]},{"name":"Retail","values":[31,37,42],"color":"AC5429"}],
 "height_cm":7,"show_values":false,"caption":"Source: sample order data"}}
```

Choose `line`, `column`, `bar` or `pie`. Each series needs one number per category. Use up to 12 charts, 52 categories and six series per chart. Pie charts accept one nonnegative series with a positive total and up to eight categories. For legible labels, split dense charts or use a table.

## Covers and page numbering

Set `include_cover` to `false` to start with the body even if the request contains cover metadata. Use a heading for the title. Omitting both cover fields has the same effect.

For a separate cover, add the following fields to the request. The cover has its own section without running headers, footers or a visible page number. Numbering starts at 1 on the following page unless `page_number_start` specifies a different value.

```json
{
  "include_cover": true,
  "document_cover": {
    "title": "Product catalog",
    "subtitle": "Winter collection",
    "author": "Sales team",
    "author_label": "Prepared by",
    "title_format": {"font_size_pt": 34, "color": "254D45"}
  },
  "layout": {
    "preset": "modern",
    "paper_size": "A4",
    "orientation": "portrait",
    "margins_cm": {"left": 2.5, "right": 2, "top": 2.5, "bottom": 2.5},
    "header": "Winter collection",
    "footer": "Page {page}",
    "footer_alignment": "right",
    "table_of_contents": true,
    "toc_title": "Contents",
    "toc_depth": 2
  }
}
```

For a logo add `"logo":{"id":"uploaded-image-id","width_cm":4}` to `document_cover`. A public image URL can replace the ID using `url`. For compatibility, supplying metadata without `include_cover` still renders a title block. In this mode `document_cover.page_break` separates the cover when true.

## Layout settings

| Field inside `layout` | Effect |
|---|---|
| `preset` | `report` is the default for new documents. `classic` retains the previous defaults. `modern` uses Carlito and teal. `editorial` uses serif type and warm brown. `minimal` uses compact sans-serif text and slate. All presets except classic use A4. |
| `paper_size`, `orientation` | A3, A4, A5, Letter or Legal. Choose portrait or landscape. |
| `margins_cm` | A single number or an object specifying top, right, bottom and left. |
| `font_name`, `font_size_pt`, `text_color` | Body typeface, point size and RGB color. PDF rendering depends on fonts available to LibreOffice. |
| `heading_font`, `heading_sizes_pt`, `accent_color` | Heading typeface, sizes in order from level 1, and brand color for headings, cover title and table headers. |
| `alignment`, `heading_alignment`, `line_spacing`, `paragraph_spacing_pt` | Left, center, right or justify. Line spacing is a multiplier. Paragraph spacing is measured after each paragraph. |
| `header`, `footer`, `header_alignment`, `footer_alignment` | Running text with optional Word fields. `{page}` is the current page number and `{pages}` counts all pages, including the cover. |
| `page_numbers`, `page_number_start` | Add an automatic number to the footer and optionally set the first displayed number. Use an explicit `{page}` in a header or footer to choose its position. |
| `table_of_contents`, `toc_title`, `toc_depth`, `toc_page_break` | Generate a native Word field from heading levels 1 through the selected depth. By default the body begins on a new page after the contents. Set `toc_page_break` to false for a short index. Refresh the field in Word after changing headings or pagination. |

## Use a DOCX as a design reference

Upload a trusted DOCX and ask the model to use it as the design for a new report. The model should pass the uploaded file ID as `layout.template_file_id`. For a [saved design](design-library.md), use `layout.template_name`.

The generator imports styles, theme, final section geometry, page borders, gutter, one or two columns, and standard, first-page and even-page headers and footers including inherited definitions and embedded logos. Check these bands for sensitive content before sharing. Omit `columns_body` and table `style` to inherit the column layout and the first table's named style.

The first nonempty example of Normal, Title, Subtitle, Caption and Heading 1–6 supplies paragraph spacing, alignment, indents and common direct font formatting. Use these styles for representative samples. The generator excludes the reference body, document properties and comments. It does not reproduce arbitrary body shapes, placeholders, individual cell decorations, custom numbering or the full sequence of section layouts.

Use the classic preset with a reference to preserve its defaults. Named presets override the reference where they set values. Explicit layout fields override preset choices. Header and footer strings replace their reference counterparts. To change the original text instead of creating a new report, use [edit_docx](usage.md#edit-a-word-document).

## Local overrides

Use `format` inside a `paragraph`, `header` or `list_item`. Supported fields are `font_name`, `font_size_pt`, `color`, `bold`, `italic`, `underline`, `alignment`, `line_spacing`, `space_before_pt`, `space_after_pt`, `page_break_before` and `keep_with_next`. Body images support `width_cm` and `alignment`. Images are scaled to fit their text column.

For [tables](tables.md), choose `header_color`, `header_text_color`, `stripe_color`, `border_color` and `font_size_pt`. Use `cell_formats` for exceptions such as `[{"row":2,"column":1,"bold":true,"fill":"F8EDD4","color":"512900","alignment":"right"}]`. Indices are zero-based, with the header in row 0. Use six-digit RGB colors with or without a leading hash.

For an existing document, include a separate format action in `edit_docx.body.edits`. Copy the address from `list_docx_elements`. The formatting affects the entire target. Use `index` for a paragraph or `cell` for a table cell. Only cells support `fill`.

```json
{"action":"format","cell":{"table":0,"row":1,"column":2},"fill":"E2F2EB","format":{"bold":true,"color":"10583E","alignment":"right"}}
```
