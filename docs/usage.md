## Usage Examples

## Table of Contents

- [PDF export](#pdf-export)
- [Edit a Word document](#edit-a-word-document)
- [Example 1: Generating a DOCX file](#example-1-generating-a-docx-file)
  - [Results Summary](#results-summary-📊)
  - [Models that support images](#models-that-support-images)
  - [Models that do not support images](#models-that-do-not-support-images)
- [Example 2: Generating a XLSX file](#example-2-generating-a-xlsx-file)
- [Example 3: Generating a PPTX file](#example-3-generating-a-pptx-file)
- [Example 4: Reviewing a DOCX file with comments](#example-4-reviewing-a-docx-file-with-comments)

### Edit a Word document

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

### PDF export

> Create a price list with five products and a table. Give me both the editable Word document and a PDF.

The Word, Excel and PowerPoint generators accept `output_format`. Set it alongside `file_name` in the tool arguments. In structured requests both fields belong inside `body`.

| Value | Files uploaded to Open WebUI |
| --- | --- |
| `original` (default) | DOCX, XLSX or PPTX |
| `pdf` | PDF only |
| `both` | Original and PDF with separate download links |

For an existing file, attach it to a saved chat and ask “Convert the attached presentation to PDF without changing the slides.” The model can use [chat_context](installation.md#chat-attachments-over-mcp) to find the upload, then call `export_pdf` with its `file_id` and full `file_name`, including the extension. The original stays in place. Password-protected and macro-enabled files are unsupported.

The Docker image includes LibreOffice. Outside Docker, install LibreOffice with Writer, Calc and Impress and put `libreoffice` or `soffice` on the server PATH. Rendering uses the server's installed fonts and worksheet print settings. Layout may differ from Microsoft Office. Allow PDF uploads in Open WebUI if you restrict file extensions.

### Example 1: Generating a DOCX file

> **Word generation modes:** `ENABLE_WORD_ELEMENT_FILLING=false` is the default mode. In this mode the LLM writes Python code and the backend executes it to generate the DOCX. This default mode supports images uploaded in the chat. `ENABLE_WORD_ELEMENT_FILLING=true` is an experimental structured mode where the model decides the logical order of document elements and their content while the backend builds the DOCX from a template instead of executing generated code. This experimental mode aims to replace code generation over time, but not all models perform well yet. The `Results Summary 📊` benchmark below gives a practical idea of which tested models performed best in this mode.

This alpha version includes both DOCX generation approaches. The examples below show the kind of output GenFilesMCP can produce in practice.

<p align="center">
  <img src="../img/NewDocxGen.png" alt="Generating DOCX Example" />
</p>

Both Word modes embed chat uploads and public web images directly in the DOCX so they remain visible offline.

#### Embed a web image

> Create a Word document introducing Python. Embed https://www.python.org/static/community_logos/python-logo.png below the heading and add the caption “Python logo”.

Use a direct HTTP or HTTPS link on the default port. The server follows up to three redirects and accepts PNG, JPEG, GIF, WebP and BMP files up to 10 MiB and 25 megapixels each. Animated images use the first frame. Links to HTML pages, private networks or sites requiring a login will fail. The server sends no Open WebUI credentials to the image host.

In `generate_word_structured`, provide exactly one source per image. A URL needs no upload or `chat_context` call.

```json
{"type":"Image","image":{"url":"https://www.python.org/static/community_logos/python-logo.png","caption":"Python logo"}}
```

For chat uploads use `{"image":{"id":"uploaded-file-id"}}`. In script mode, pass URLs and upload IDs together in `images_list` in the order the script expects.

<p align="center">
  <img src="../img/new_docx_example.png" alt="Generating DOCX Example" />
</p>

Your assistant can generate documents with one column or two columns for academic papers.

You can find results like this in the `example\DOCX` folder of the repository. Each document was exported manually as .pdf to be able to view the results in github, but you can find the original .docx files in the same folder.

#### Results Summary 📊

Scoring scale: `1 = full star`, `0.5 = half star`, `0 = empty star`.

Criteria (brief):
- **C1 Image Use**: correct and meaningful integration of provided images.
- **C2 Structure**: logical flow and coherence.
- **C3 Word Elements**: good use of title/sections/tables/lists/images/formatting.
- **C4 Depth**: ability to develop the topic with complete, well-elaborated paragraphs (not short, shallow ones).
- **C5 First-Try Success**: generated successfully on first attempt.

##### Models that support images

<table align="center">
  <thead>
    <tr>
      <th>Model</th>
      <th>C1</th>
      <th>C2</th>
      <th>C3</th>
      <th>C4</th>
      <th>C5</th>
      <th>Total</th>
      <th>Stars</th>
    </tr>
  </thead>
  <tbody>
    <tr><td>GPT 4.1 mini</td><td>0</td><td>1</td><td>0.5</td><td>0.5</td><td>1</td><td>3.0</td><td>★★★☆☆</td></tr>
    <tr><td>GPT 5.1 mini</td><td>0.5</td><td>0.5</td><td>1</td><td>0.5</td><td>1</td><td>3.5</td><td>★★★⯪☆</td></tr>
    <tr><td>GPT 5.1 Codex mini</td><td>0.5</td><td>1</td><td>0.5</td><td>1</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
    <tr><td>GPT 5.2</td><td>1</td><td>1</td><td>0.5</td><td>1</td><td>1</td><td>4.5</td><td>★★★★⯪</td></tr>
    <tr><td>Claude 3 Haiku</td><td>0</td><td>1</td><td>0.5</td><td>0.5</td><td>1</td><td>3.0</td><td>★★★☆☆</td></tr>
    <tr><td>Claude Haiku 4.5</td><td>1</td><td>1</td><td>1</td><td>1</td><td>1</td><td>5.0</td><td>★★★★★</td></tr>
    <tr><td>Google Gemini 3 Flash Preview</td><td>0.5</td><td>1</td><td>1</td><td>1</td><td>0</td><td>3.5</td><td>★★★⯪☆</td></tr>
    <tr><td>Gemini 3 Pro Preview</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0.0</td><td>☆☆☆☆☆</td></tr>
    <tr><td>Grok Code 4.1 Fast</td><td>1</td><td>1</td><td>0.5</td><td>0.5</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
    <tr><td>Kimi K2.5</td><td>1</td><td>1</td><td>1</td><td>1</td><td>1</td><td>5.0</td><td>★★★★★</td></tr>
    <tr><td>Mistral 14B 2512</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0.0</td><td>☆☆☆☆☆</td></tr>
    <tr><td>Qwen3 VL 8B Thinking</td><td>0.5</td><td>0.5</td><td>1</td><td>0</td><td>1</td><td>3.0</td><td>★★★☆☆</td></tr>
  </tbody>
</table>

##### Models that do not support images

<table align="center">
  <thead>
    <tr>
      <th>Model</th>
      <th>C1</th>
      <th>C2</th>
      <th>C3</th>
      <th>C4</th>
      <th>C5</th>
      <th>Total</th>
      <th>Stars</th>
    </tr>
  </thead>
  <tbody>
    <tr><td>Grok Code Fast 1</td><td>N/A</td><td>1</td><td>1</td><td>1</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
    <tr><td>DeepSeek V3.1 Terminus</td><td>N/A</td><td>1</td><td>1</td><td>1</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
  </tbody>
</table>


- 🏆 **Best overall**: Claude Haiku 4.5 and Kimi K2.5 (5.0/5).
- ✅ **Acceptable performance (4.0 to <5.0)**: GPT 5.2 (4.5), GPT 5.1 Codex mini (4.0), Grok Code 4.1 Fast (4.0), Grok Code Fast 1 (4.0), DeepSeek V3.1 Terminus (4.0).
- ⚠️ **Weakest results**: Gemini 3 Pro Preview (0.0) and Mistral 14B 2512 (0.0).
- ℹ️ In this evaluation, **C1 = 0** means the model failed to call the tool needed to identify attached images.
- 🔎 Content factuality, hallucinations, and technical correctness were **not** evaluated here, because this benchmark focuses on structure, tool use, and first-pass execution; users must validate factual quality independently.


> If your model does not have vision capabilities do not attach images in the chat, as the agent will not be able to see them and include them in the document.

### Example 2: Generating a XLSX file


<p align="center">
  <img src="../img/excel1.png" alt="Generating XLSX Example 1" />
</p>

Open the generated file in Excel:

<p align="center">
  <img src="../img/excel2.png" alt="Generating XLSX Example 2" />
</p>

> **Example files**: You can find example XLSX files in the `example` folder.

### Example 3: Generating a PPTX file

In this example, another MCP server was used for web research and GenFiles MCP Server was used to generate a PowerPoint presentation:

<p align="center">
  <img src="../img/powerpoint1.png" alt="Generating PPTX Example 1" />
</p>

Open the generated file in PowerPoint:

<p align="center">
  <img src="../img/powerpoint2.png" alt="Generating PPTX Example 2" />
</p>

> **Example files**: You can find example PPTX files in the `example` folder.

### Example 4: Reviewing a DOCX file with comments

The review feature allows the agent to analyze uploaded documents and add structured comments for improvements.

<p align="center">
  <img src="../img/reviewer1.png" alt="Review Example 1" />
</p>

<p align="center">
  <img src="../img/reviewer2.png" alt="Review Example 2" />
</p>

**Workflow:**
1. User uploads `History_of_Neural_Nets_Summary.docx` to the chat
2. User requests a review with comments for corrections, grammar suggestions, and idea enhancements
3. Agent calls the GenFiles MCP tool `chat_context` to retrieve the file ID and name
4. Agent uses the `list_docx_elements` tool to analyze the document structure
5. Agent calls the `review_docx` tool to add comments to specific elements

**Result:**

<p align="center">
  <img src="../img/docxcomments.png" alt="DOCX Comments" />
</p>

> **Example files**: Find the reviewed document in the `example` folder: `History_of_Neural_Nets_Summary_69d1751b-577b-4329-beca-ac16db7acdbd_reviewed.docx`

> Generated using the GenFiles MCP Server and GPT-5 mini

> The review functionality preserves the original formatting while adding structured comments
