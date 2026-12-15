This tool is designed to generate Word documents for reports or academic papers. The input required is a JSON object structured as follows:

- `document_cover`: Optional. Omit for a document without a cover. Only include fields with useful values.
  - `title`: The title of the document.
  - `subtitle`: An optional subtitle for additional context.
  - `description`: A brief description of the document's purpose.
  - `author`: The author's name.
  - `month`: The month of publication (e.g., "January").
  - `year`: The year of publication (e.g., "2024").
  - `page_break`: A boolean indicating whether to start the body content on a new page.
- `columns_body`: Use `1` (default) or `2` text columns.
- `document_elements`: An ordered list of elements that make up the document body.
- `file_name`: The name of the output file (without the file extension).
- `output_format`: Use `pdf` for PDF only, `both` for DOCX and PDF, or `original` for DOCX (default). Return all download links unchanged.

### Guidelines for Document Elements:

Prefer separate entries in reading order, e.g. `[{"header":{"level":1,"text":"Coffee"}},{"paragraph":{"text":"Our selection."}}]`. The server also accepts grouped fields and expands the heading first, followed by the other fields in their supplied order. Omit `type` to let the server infer it.

- `ParagraphBody`: Used for regular paragraphs. **Do not use this type for headers, lists, tables, images, or equations**, as the backend will fail to generate the document.
- `ParagraphHeader`: Used for section headers.
- `ParagraphListItem`: Used for list items. Note that list items do **not support Markdown formatting** for bold or italic text. Do not use this type for equations.
- `Table`: Create editable Word tables. Put all settings directly inside `table`. Keep layout instructions out of the caption.
  Prefer relative weights unless exact measurements are requested. Fixed widths must fit the available text column. Use only supported field names and never invent color or border options.
  Example: `{"type":"Table","table":{"table_headers":["Item","Description","Price"],"table_rows":[["Tea","Green tea","3.00"]],"column_weights":[1,3,1],"column_alignments":["left","left","right"],"row_heights_cm":[1,null],"style":"Table Grid","repeat_header":true}}`
  Use `column_weights` to fit the text area or `column_widths_cm` for fixed sizes. For different cell boundaries per row use e.g. `column_widths_cm: [3,8,3]` with `cell_widths_cm: [null,[4,7,3]]`. Include the header first in all per-row settings. Omit sizing to use Word's automatic layout.
- `Image`: Embed a user-provided direct image link as `{"type":"Image","image":{"url":"https://example.org/photo.jpg","caption":"Photo"}}`. Copy the link exactly, including its query string. Skip chat_context for URLs. For a chat upload use `{"image":{"id":"uploaded-file-id"}}`. Supply exactly one source. Captions are optional.
- `Equation`: Used for equations.

The final goal of this tool is to create a well-structured Word document, prioritizing the selection of the best logical order for the document and the correct element types so that the user can obtain a professionally formatted document that is easy to read and ready to be shared or published.

