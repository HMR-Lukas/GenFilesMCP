# Usage examples

Start with the [sample files and prompts](../example/README.md). The JSON snippets below show tool inputs for developers. Open WebUI users can try the quoted prompts directly.

- [Create a Word document](#create-a-word-document)
- [Edit a Word document](#edit-a-word-document)
- [Review a Word document](#review-a-word-document)
- [Create a workbook or presentation](#create-a-workbook-or-presentation)
- [PDF export](#pdf-export)

## Create a Word document

> Create a coffee menu with a heading and a table of three coffees. Use columns for the name, tasting notes and price. Right-align prices and omit the cover.

See [Word layout](word-layout.md) and [editable tables](tables.md) for styling. For a document with existing placeholders, follow the [template workflow](word-advanced.md).

Word documents embed chat uploads and public web images directly in the DOCX so they remain visible offline.

### Place an image beside text

> Write two short paragraphs about the coffee in the attached photo. Place the photo to the right of both paragraphs. Add a full-width paragraph below and return Word and PDF copies.

Use one `text_image` element in `generate_word_structured`. Keep `columns_body` at 1. Two page columns fill sequentially, so a short passage and its image may both land in the first column.

```json
{
  "text_image": {
    "text": "**House blend**\nA smooth coffee with notes of cocoa and hazelnut.",
    "image_side": "right",
    "image": {"id": "uploaded-file-id", "width_cm": 6, "caption": "House blend"}
  }
}
```

Set `image_side` to `left` to reverse the layout. For a web image replace `id` with `url`. This block uses a borderless Word table with two editable cells. The picture defaults to 40% of the space available after the gap and is capped at 65%. The next element starts below the taller cell.

### Embed a web image

> Create a Word document introducing Python. Embed https://www.python.org/static/community_logos/python-logo.png below the heading and add the caption “Python logo”.

Use a direct HTTPS link on the default port. The server follows up to three redirects and accepts PNG, JPEG, GIF, WebP and BMP files up to 10 MiB and 25 megapixels each. Animated images use the first frame. Links to HTML pages, private networks or sites requiring a login will fail. The server sends no Open WebUI credentials to the image host.

In `generate_word_structured`, provide exactly one source per image. A URL needs no upload or `chat_context` call.

```json
{"type":"Image","image":{"url":"https://www.python.org/static/community_logos/python-logo.png","caption":"Python logo"}}
```

For chat uploads use `{"image":{"id":"uploaded-file-id"}}`.

<p align="center">
  <img src="../img/new_docx_example.png" alt="Generating DOCX Example" />
</p>

Your assistant can generate documents with one column or two columns for academic papers.

## Edit a Word document

See [Word version checks and structural edits](word-versions.md) for previews, version protection and table operations.

> In the attached price list change the price of tea from 4.90 to 5.20. Add a paragraph after the introduction explaining when the new price takes effect. Return both Word and PDF copies.

1. Use `chat_context` to identify the uploaded DOCX. Pass its ID and original filename to `list_docx_elements`.
2. Read `body` in document order. Copy the original paragraph `index` or the exact `cell` coordinates. Empty paragraphs still count towards the index. Use the indices returned by the tool, even after inserting paragraphs.
3. Call `edit_docx` with a request like the following inside `body`. Substitute the actual file ID, filename, addresses and text.

```json
{
  "file_id": "uploaded-file-id",
  "file_name": "Prices.docx",
  "output_format": "both",
  "edits": [
    {"cell": {"table": 0, "row": 1, "column": 1}, "find": "4.90", "text": "5.20"},
    {"action": "insert_after", "index": 1, "text": "The new price applies from 1 January."}
  ]
}
```

The default action is `replace`. A `find` value must match exactly once within the target, including case and punctuation. Without `find`, the entire paragraph or single-paragraph cell is replaced. Use an empty replacement to clear text. Use `insert_before` or `insert_after` with a target, or `append` without a target to add a paragraph at the end. New text is plain text.

Edits run in order against the original addresses. A failed edit cancels the batch before upload. The error identifies the zero-based edit position. A successful edit creates a new file with the suffix `_edited`. Select `original` (DOCX, default), `pdf` or `both`. When requesting both, check the separate upload results.

The editor preserves existing text runs and copies media and styles from the source package. New text across multiple styles can inherit the first affected style. Paragraphs with tracked revisions, fields, equations or complex separators may require manual editing. The `read_only` list provides supplementary information such as headers, footers, comments, notes, nested tables and image metadata. It does not interpret image pixels or reproduce the visual page layout.

## Review a Word document

Upload the [sample summary](../example/word/review/summary.docx) and try this prompt.

> Review the attached document for grammar and clarity. Add Word comments explaining your suggestions and leave the original text intact.

The assistant uses `chat_context` to locate the upload, reads paragraph and cell addresses with `list_docx_elements`, then calls `review_docx`. Compare the [annotated example](../example/word/review/summary-reviewed.docx) with the original. For changes you can accept or reject in Word, request [tracked revisions](word-advanced.md#track-text-changes).

## Create a workbook or presentation

### Excel

See [Excel designs and inspection](excel.md) for presets, saved templates and custom fonts.

> Create a workbook with two sheets for coffee and tea. Include item, quantity and unit price. Use numbers for prices and return the spreadsheet and PDF.

### PowerPoint

See the [PowerPoint guide](powerpoint.md) for uploaded images, editable charts, tables, speaker notes and targeted edits.

> Create a title slide and three slides with short bullet points on coffee roasting. Return the editable presentation.

## PDF export

> Create a price list with five products and a table. Give me both the editable Word document and a PDF.

The Word, Excel and PowerPoint generators accept `output_format`. Set it alongside `file_name` in the tool arguments. In structured requests both fields belong inside `body`.

| Value | Files uploaded to Open WebUI |
| --- | --- |
| `original` (default) | DOCX, XLSX or PPTX |
| `pdf` | PDF only |
| `both` | Original and PDF with separate download links |

For an existing file, attach it to a saved chat and ask “Convert the attached presentation to PDF without changing the slides.” The model can use [chat_context](installation.md#chat-attachments-over-mcp) to find the upload, then call `export_pdf` with its `file_id` and full `file_name`, including the extension. The original stays in place. Password-protected and macro-enabled files are unsupported.

The Docker image includes LibreOffice. Outside Docker, install LibreOffice with Writer, Calc and Impress and put `libreoffice` or `soffice` on the server PATH. Rendering uses the server's installed fonts and worksheet print settings. Layout may differ from Microsoft Office. Allow PDF uploads in Open WebUI if you restrict file extensions.

The Docker exporter uses tagged PDF output with bookmarks, original image resolution and high-quality JPEG compression. It includes Noto fonts for CJK and complex scripts and Symbola for symbols and some monochrome emoji. These fallback fonts can change line breaks. PDF inspection extracts UTF-8 text and flags replacement characters. Check the preview as well, since extractable text alone does not guarantee visible glyphs. Color emoji and every possible script or font combination are not guaranteed.

For new Word reports, [automatic pagination checks](quality-checks.md#word-pagination) can reduce excess whitespace before the files are uploaded.
