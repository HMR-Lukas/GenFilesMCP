# Word templates, revisions and page layout

## Fill a DOCX

Create a DOCX with placeholders such as `{{kunde}}` and `{{datum}}`. Upload it in Open WebUI or save it in the [design library](design-library.md). Use `fill_word_template` to keep the document body, tables, headers and footers. For a new document that only borrows a design, use `generate_word_structured` with `layout.template_name`.

First send this tool body, substituting the actual file ID.

```json
{"template_file_id":"UPLOAD_ID","inspect_only":true}
```

Copy the returned `source_version` into `expected_version` on the next call. For a library file replace `template_file_id` with `template_name` in both calls.

```json
{
  "template_file_id":"UPLOAD_ID",
  "expected_version":"VERSION_FROM_INSPECTION",
  "file_name":"Angebot",
  "output_format":"both",
  "values":{
    "kunde":"Café Morgenrot","nr":"A-2026-042","datum":"15.12.2026",
    "frist":"15.01.2027","gesamt":"254,00 €"
  },
  "records":{"pos":[
    {"name":"Espresso Classico","menge":"5","preis":"24,00 €","summe":"120,00 €"},
    {"name":"Hausmischung","menge":"4","preis":"20,00 €","summe":"80,00 €"},
    {"name":"Äthiopien Sidamo","menge":"2","preis":"27,00 €","summe":"54,00 €"}
  ]}
}
```

Write literal placeholders such as `{{kunde}}` in body paragraphs, table cells, headers or footers. Names can contain letters, digits, underscores, dots and hyphens. Supply single-line strings. Provide totals explicitly. The tool does not evaluate formulas or scripts.

To repeat a styled data row, put fields such as `{{pos.name}}` and `{{pos.preis}}` in that row. Use one group per simple row without merged cells, nested tables, drawings or Word fields. Supply at least one record with all required keys. Alternatively place `{{pos}}` alone in a plain body paragraph to build a table with the record keys as column names.

The copy retains other content, including metadata and comments. Review it before sharing.

## Track text changes

Use [the edit workflow](word-versions.md) with `track_changes: true` and an optional `revision_author`. For example, after listing the filled offer, use its actual paragraph index in this edit.

```json
{
  "file_id":"UPLOAD_ID","file_name":"Angebot.docx",
  "track_changes":true,"revision_author":"Vertrieb",
  "edits":[{"index":6,"find":"14 Tagen","text":"30 Tagen"}]
}
```

The DOCX contains native Word revisions and enables tracking for subsequent edits. Word users can accept or reject them. The PDF, comparison and element list show the proposed text. Use plain text replacements in paragraphs or cells and paragraph insertions. Choose a target without pending revisions or links. Use a separate preview and comparison for formatting or structural edits.

## Mix portrait and landscape pages

Use this body with `generate_word_structured`. Section breaks start a new page and inherit omitted settings. You can also set `paper_size`, `columns` and `margins_cm` per section. The watermark applies to the whole document. Set `include_cover` inside the watermark to control its appearance on a separate cover.

```json
{
  "file_name":"Report",
  "layout":{"page_numbers":true,"watermark":{"text":"DRAFT","diagonal":true,"include_cover":false}},
  "document_elements":[
    {"header":{"level":1,"text":"Overview"}},
    {"section_break":{"orientation":"landscape","columns":1}},
    {"table":{
      "table_headers":["Region","Product","Units"],
      "table_rows":[["West","Coffee","5"],["","Tea","3"]],
      "cell_padding_cm":0.2,
      "merge_cells":[{"row":1,"column":0,"end_row":2}],
      "cell_formats":[{"row":1,"column":0,"vertical_alignment":"center",
        "borders":{"right":{"style":"double","width_pt":1,"color":"164B46"}}}]
    }},
    {"section_break":{"orientation":"portrait"}},
    {"paragraph":{"text":"End of report"}}
  ]
}
```

Number rows and columns from zero before merging. Row zero contains the headers. Use inclusive `end_row`, `end_column` or both for a rectangle. Keep regions separate and avoid spanning a repeating header. Set `padding_cm` to a number or an object with individual sides. For an existing cell use `edit_docx` with `action: "format"` and place padding, borders and vertical alignment inside `cell_layout`. See [table edits](word-versions.md) for splitting and merging existing cells.
