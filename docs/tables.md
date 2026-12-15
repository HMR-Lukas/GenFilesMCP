# Create editable Word tables

Use `generate_word_structured` to create tables you can edit in Word. To enable it, set `ENABLE_WORD_ELEMENT_FILLING=true` on the GenFiles server and restart it. The [development setup](#local-development-with-docker-compose) below already enables this option.

## Try it in Open WebUI

Enable the GenFiles connection in a chat with a model that supports tool calls. Try this prompt.

> Create a Word document with two editable tables comparing five teas. Use columns for product, description and price. Right-align prices and repeat the header on each page. In the first table use relative widths of 1, 3 and 1. In the second use Table Grid with fixed widths of 3, 8 and 3 cm. Make each header at least 1 cm high. Give me the download link.

## Table options

Add an element like this to `document_elements`. Only `table_headers` and `table_rows` are required inside `table`. Each row must have one string per column.

```json
{
  "type": "Table",
  "table": {
    "caption": "Price list",
    "table_headers": ["Product", "Description", "Price"],
    "table_rows": [["Tea", "Green tea", "$4.90"], ["Coffee", "Whole beans", "$8.50"]],
    "column_widths_cm": [3, 8, 3],
    "cell_widths_cm": [null, [4, 7, 3], null],
    "row_heights_cm": [1, null, null],
    "column_alignments": ["left", "left", "right"],
    "style": "Table Grid",
    "repeat_header": true
  }
}
```

- Omit widths for automatic sizing. To fit the available text area, replace both fixed width fields with `"column_weights": [1, 3, 1]`.
- Choose fixed widths that fit the page. In `cell_widths_cm`, every row must have the same total width. A null row inherits `column_widths_cm`.
- Both row settings start with the header. Heights are minimums in centimeters. Use `null` for automatic height.
- Rows stay together across page breaks by default. Use `repeat_header: true` to repeat the column names. Use `allow_row_split: true` to allow a row to continue on the next page. A row taller than the printable area may span pages in either mode.
- Set each column to `left`, `center` or `right`. Alignment includes the header.
- Choose `Light List Accent 1` (default), `Light Shading Accent 1`, `Table Grid` or `Normal Table`.

The server rejects unsupported table fields and oversized fixed widths. The error reports the available width in centimeters. For a table that adapts to one or two text columns, use `column_weights` instead of fixed widths.

## Review a price in an existing table

Ask the model to list the cells in a saved DOCX file with `list_docx_elements`. Tables appear between paragraphs in reading order. Paragraph indices still count empty paragraphs and exclude tables. Each cell has its own zero-based address. Copy that address into a `review_docx` comment.

```json
{"cell": {"table": 0, "row": 1, "column": 2}, "comment": "Please verify this price."}
```

In the example above, the target is the third visible cell of the first data row. The header occupies row zero. A horizontally merged cell counts once. To comment on a paragraph, pass `index` instead of `cell`. The response includes `review.applied` and `review.rejected` with zero-based request positions and reasons. If all comments are rejected, no file is uploaded.

## Local development with Docker Compose

For an existing Open WebUI container, replace `YOUR_WEBUI_CONTAINER` with its name from `docker ps`. Create the network once and reconnect Open WebUI if you recreate its container. Only connect trusted containers because other GenFiles tools can execute Python.

```sh
docker network create genfiles-dev
docker network connect --alias open-webui genfiles-dev YOUR_WEBUI_CONTAINER
docker compose -f docker-compose.yml -f compose.dev.yaml up -d --build
```

In Open WebUI, add an external MCP server using Streamable HTTP, the URL `http://genfiles-mcp:8016/mcp` and session token authentication. This address is internal to Docker.

The development configuration mounts the source code read-only. Restart after editing code, refresh the connection after schema changes and rebuild after dependency changes.

```sh
docker restart gen_files_mcp
docker exec gen_files_mcp /app/.venv/bin/python -m unittest discover -s tests
docker logs --tail 30 gen_files_mcp
```
