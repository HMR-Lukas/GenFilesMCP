This tool is designed to generate Word documents for reports or academic papers. The input required is a JSON object structured as follows:

- `include_cover`: Default to false unless a cover is requested. False suppresses all cover metadata. For a document title without a cover use a level 1 header as the first body element. True creates a separate, unnumbered cover page.
- For a reusable Office brand set layout.brand_name from list_design_assets.brands. Its logo appears on an existing cover or title block.
- For a saved design use `layout.template_name` from list_design_assets and omit template_file_id. Only pass requested overrides. Use exact family names in layout.font_name and layout.heading_font. To install a Google font on request call save_design_asset with google_font first if missing. For a new uploaded font use file_id and file_name. Confirm successful installation before promising PDF font fidelity.
- `document_cover`: Optional. Omit when include_cover is false. Only include fields with useful values.
  - `title`: The title of the document.
  - `subtitle`: An optional subtitle for additional context.
  - `description`: A brief description of the document's purpose.
  - `author`: The author's name.
  - `month`: The month of publication (e.g., "January").
  - `year`: The year of publication (e.g., "2024").
  - `logo`: Optional image object with id or url and width_cm.
  - `title_format`: Optional text formatting. Use author_label to localize the author prefix.
  - `page_break`: Legacy option when include_cover is omitted. False places metadata above the body.
- `layout`: Optional. Presets: report (default for new documents), classic, modern, editorial, minimal. Example: `{"preset":"modern","paper_size":"A4","orientation":"portrait","margins_cm":2,"accent_color":"#155B58","font_name":"Arial","font_size_pt":11,"header":"Company","footer":"Page {page} / {pages}","table_of_contents":true}`. Set table_of_contents only when there are headings. Use page_numbers=true for an automatic footer number. For a user-provided Word design use layout.template_file_id from chat_context. Do not copy the reference content.
- `columns_body`: Use `1` (default) or `2` flowing newspaper columns. For an image next to text use `text_image` and one column. For a DOCX reference omit columns_body, preset, table style, fonts, margins, header and footer unless the user asks for an override. The reference supplies those settings.
- For multi-page tables set repeat_header=true. Keep allow_row_split=false unless the user specifically requests split rows.
- `document_elements`: An ordered list of elements that make up the document body.
- `file_name`: The name of the output file (without the file extension).
- `output_format`: Use `pdf` for PDF only, `both` for DOCX and PDF, or `original` for DOCX (default). Return all download links unchanged.

### Guidelines for Document Elements:

Prefer separate entries in reading order, e.g. `[{"header":{"level":1,"text":"Coffee"}},{"paragraph":{"text":"Our selection."}}]`. The server also accepts grouped fields and expands the heading first, followed by the other fields in their supplied order. Omit `type` to let the server infer it.

Style a header, paragraph or list inside its own `format` object, e.g. `{"paragraph":{"text":"Note","format":{"font_size_pt":14,"bold":true,"color":"#235586","alignment":"center","space_after_pt":10}}}`. Use `format.page_break_before` on a heading to start a new page. Colors are six-digit RGB hex values.

- Use a short title, logical heading levels and concise paragraphs. Use role="lead" once for a report introduction, role="quote" for a quotation and role="note" sparingly for a key takeaway. Avoid duplicating a heading as a chart title.
- `Chart`: For numeric comparisons or trends create an editable chart, e.g. `{"chart":{"kind":"column","title":"Orders","categories":["Jan","Feb"],"series":[{"name":"Units","values":[24,36]}],"show_values":true}}`. Use line for time series, bar for long labels, pie for simple shares. Supply real numbers and one value per category. Never invent missing figures. Use short categories and avoid crowded labels.
- `ParagraphBody`: Used for regular paragraphs. **Do not use this type for headers, lists, tables, images, or equations**, as the backend will fail to generate the document.
- `ParagraphHeader`: Used for section headers.
- `ParagraphListItem`: Used for list items. Note that list items do **not support Markdown formatting** for bold or italic text. Do not use this type for equations.
- `Table`: Create editable Word tables. Put all settings directly inside `table`. Keep layout instructions out of the caption.
  Prefer relative weights unless exact measurements are requested. Use header_color for the header background, header_text_color, stripe_color, border_color and cell_formats for overrides. For example `"cell_formats":[{"row":1,"column":2,"fill":"FFEEDD","bold":true}]`. Row zero is the header.
  Example: `{"type":"Table","table":{"table_headers":["Item","Description","Price"],"table_rows":[["Tea","Green tea","3.00"]],"column_weights":[1,3,1],"column_alignments":["left","left","right"],"row_heights_cm":[1,null],"style":"Table Grid","repeat_header":true}}`
  Use `column_weights` to fit the text area or `column_widths_cm` for fixed sizes. For different cell boundaries per row use e.g. `column_widths_cm: [3,8,3]` with `cell_widths_cm: [null,[4,7,3]]`. Include the header first in all per-row settings. Omit sizing to use Word's automatic layout.
- `TextImage`: For a picture beside text, place both in one element, e.g. `{"text_image":{"text":"Our coffee.","image_side":"right","image":{"id":"uploaded-file-id","caption":"Coffee"}}}`. Choose left or right for the picture. Use image.url instead of image.id for a direct HTTPS image. Optional image.width_cm sets the picture width. Separate paragraphs with newlines. The following element resumes normal flow.
- `Image`: Embed a user-provided direct image link as `{"type":"Image","image":{"url":"https://example.org/photo.jpg","caption":"Photo"}}`. Copy the link exactly, including its query string. Skip chat_context for URLs. For a chat upload use `{"image":{"id":"uploaded-file-id"}}`. Supply exactly one source. Supply descriptive alt_text. Keep the full image by default. Only for a requested crop use fit="cover" with height_cm. Captions are optional.
- `Equation`: Used for equations.

The final goal of this tool is to create a well-structured Word document, prioritizing the selection of the best logical order for the document and the correct element types so that the user can obtain a professionally formatted document that is easy to read and ready to be shared or published.
- Set quality_check=true for multi-page reports, complex layouts, or a requested check or preview. Keep repair_layout=true to try one verified pagination improvement. Set it to false if exact spacing must be preserved. Mention applied changes from quality.layout_adjustment. Include the preview, page count, table findings, possible font substitutions and unchecked items in the response.

- For a text watermark set layout.watermark to {"text":"DRAFT","include_cover":false}.
- Insert {"section_break":{"orientation":"landscape","columns":1}} between content blocks to start a new page. Switch back with another section_break. Unspecified settings carry forward.
- For tables set cell_padding_cm, cell_formats with vertical_alignment, padding_cm and borders per side, and merge_cells with zero-based row, column and inclusive end_row or end_column. Format merged cells at the top left. Keep repeated headers separate from data rows.
