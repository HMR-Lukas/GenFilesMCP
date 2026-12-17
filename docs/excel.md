# Excel files

## Create a workbook

> Create a price list with the Coffee.excel.json design. Keep the product codes as text. Return Excel and PDF.

Pass these settings inside the `generate_excel` tool's `body`.

```json
{
  "file_name": "Menu",
  "layout": {"template_name": "Coffee.excel.json", "font_size": 12},
  "sheets": [{
    "name": "Drinks",
    "title": "Coffee menu",
    "table_name": "CoffeeMenu",
    "headers": ["Code", "Drink", "Price"],
    "columns": {
      "Code": {"type": "text"},
      "Drink": {"width": 24},
      "Price": {"type": "currency", "currency": "EUR", "decimals": 2}
    },
    "rows": [["00123", "Espresso", 2.8], ["00124", "Latte", 3.5]]
  }],
  "output_format": "both"
}
```

The header and optional title stay frozen and repeat on printed pages. Columns adjust to the displayed values up to the configured width. Long text wraps. Wide sheets switch to landscape and print one page across. Check the PDF preview for readability when there are many columns.

## Native tables and column types

Set `table_name` for one native Excel table per sheet. A table always includes filter buttons and needs at least one data row and unique, nonempty headers. Use a workbook-wide unique identifier of up to 100 ASCII letters, digits and underscores starting with a letter or underscore. Avoid cell references. Omit the name to keep a plain range with the design's filter settings. A title moves the header to row 2 and remains outside the sortable range.

The optional `columns` object uses exact header names. Unspecified columns retain their original types. All columns accept null for blank cells, a width of 8–100 and an alignment of `left`, `center` or `right` via `align`.

| Type | Input | Display |
| --- | --- | --- |
| general | Any supported cell value | Excel default |
| text | String such as `"00123"` | Literal text |
| integer | Whole number | Grouped digits |
| number | Number | Two decimal places by default |
| currency | Number | EUR by default, also USD, GBP and CHF |
| percent | Fraction such as 0.15 | 15.0% by default |
| date | ISO string such as `"2026-12-16"` | Excel date displayed as 16.12.2026 |

Set `decimals` from 0 to 6 for number, currency or percent. This changes presentation only. The export check verifies the table name, range and column formats in addition to the data.

Each file is reopened before publication. Sheet names, dimensions, cell types and values must match the request. This check also runs when `quality_check` is off. Set it to true for an additional [PDF check](quality-checks.md). Use strings for codes and long identifiers. Integer inputs above 15 digits are rejected. Formula-like strings stay literal.

## Calculated columns and totals

This example produces two editable amounts of €14.70 and €17.00 and a filtered total of €31.70.

```json
{
  "file_name": "Offer",
  "layout": {"preset": "modern"},
  "sheets": [{
    "name": "Sales",
    "title": "December offer",
    "table_name": "OfferItems",
    "headers": ["Item", "Quantity", "Price", "Discount", "Amount"],
    "columns": {
      "Quantity": {"type": "integer", "total": "sum"},
      "Price": {"type": "currency"},
      "Discount": {"type": "percent"},
      "Amount": {"type": "currency", "formula": "ROUND([Quantity]*[Price]*(1-[Discount]),2)", "total": "sum"}
    },
    "total_label": "Total",
    "rows": [["Tea", 3, 4.9, 0, null], ["Coffee", 2, 10, 0.15, null]]
  }, {
    "name": "Summary",
    "headers": ["Average amount"],
    "columns": {"Average amount": {"type": "currency"}},
    "rows": [[{"formula": "AVERAGE('Sales'!E3:E4)"}]]
  }]
}
```

Use null in calculated columns. A bracketed header selects a value on the current row. A1 references use the exact row given for every generated formula. A title at A1 moves the first data row to row 3. Quote sheet names containing spaces with single quotes and double any apostrophe inside the name.

Expressions support parentheses, comparisons, text in double quotes, concatenation with `&`, arithmetic with `+ - * / %`, `ROUND(value, digits)`, `IF(B2>0,A2/B2,0)`, `IFERROR(A2/$B$2,0)` and `SUM`, `COUNT`, `AVERAGE`, `MIN` or `MAX` over one reference or rectangle. Use English function names, commas and decimal points. Only references to data or totals within this workbook are allowed. Each expression is limited to 400 characters and 80 tokens. A workbook can have up to 25,000 formula cells and 500,000 referenced cells in user expressions, counting repetitions.

Use `total` on individual columns for `sum`, `average`, `count` (numeric values), `min` or `max`. The generator adds one SUBTOTAL row after the data, outside the filter range. Use `total_label` if the first column has no aggregate. In a native table the totals row belongs to the table.

LibreOffice calculates a temporary copy. The generator transfers numeric, text and boolean results to the original XLSX and reopens it to check formulas and cached values. Missing LibreOffice, invalid references, circular dependencies and calculation errors prevent publication. The Docker configuration runs the calculation with the same network restrictions and process limits as PDF export. Reading an uploaded file with `inspect_xlsx` never triggers calculation.

### Conditional calculations, lookups and time series

| Task | Formula example | Requirements |
| --- | --- | --- |
| Sum by region | `SUMIF(A2:A8,"North",C2:C8)` | Use `COUNTIF(A2:A8,"North")` for counts or `AVERAGEIF` for the mean. |
| Filter by multiple conditions | `SUMIFS(C2:C8,A2:A8,"North",B2:B8,">="&D2)` | `AVERAGEIFS` also starts with the result range. `COUNTIFS` takes only range and criterion pairs. All ranges must have equal dimensions. |
| Find a price | `VLOOKUP(A2,Prices!$A$2:$C$30,3,FALSE)` | Provide the column number within the range and use exact match mode `FALSE` or `0`. |
| Find a label | `XLOOKUP(A2,Prices!$A$2:$A$30,Prices!$B$2:$B$30,"Unknown")` | Use a cell or literal key and equal-sized vectors. The fallback is optional. Only exact mode `0` is supported. |
| Combine two functions | `INDEX(B2:B8,MATCH("Tea",A2:A8,0))` | Use exact `MATCH` mode 0. For a matrix, provide both row and column to `INDEX`. |
| Classify rows | `IF(AND([Amount]>0,NOT([Status]="Closed")),"Open","Other")` | `OR` and nested comparisons are supported. Use general columns for booleans or mixed types. |
| Extract dates | `YEAR([Date])`, `MONTH([Date])`, `DAY([Date])` | Use actual date cells. Set type `date` for `DATE(2026,1,1)` or `TODAY()`. The cached day reflects the server date at calculation time. |
| Percentage change | `PERCENT_CHANGE([Current],[Previous])` | Use type `percent`. This expands to current divided by previous minus one. Wrap in `IFERROR` only if a fallback makes sense for the data. |
| Running total | `RUNNING_SUM([Amount])` | In a generated column, the range runs from the first data row through the current row. When editing existing cells, use explicit references like `SUM($C$2:C5)`. |

The generator expands the two arithmetic helpers into Excel formulas. Each running total counts its whole range toward the workbook reference budget. A running total over 1,000 rows alone would exceed 500,000 references. Use a previous-total-plus-current-value formula for longer series.

For compatibility with the server calculator, XLOOKUP is saved as INDEX with MATCH. Cell keys use ISTEXT and restricted SUBSTITUTE expressions to escape wildcard characters. An optional fallback uses IFERROR and therefore also catches errors other than missing keys. Approximate, reverse and spilling lookups are outside this subset. The same length and token limits apply after expansion.

## Choose a design

For a rendered check set `quality_check` to true. See [Excel quality checks](quality-checks.md#excel-quality-checks) for coverage, warnings and the optional width correction during generation.

Set `layout.preset` to one of the following options.

| Preset | Appearance |
| --- | --- |
| classic | Default teal header with gridlines |
| modern | Teal header with alternating rows and filters |
| finance | Compact navy header with alternating rows and filters |
| minimal | Light header with gridlines hidden |
| [quote](../src/excel_examples/quote.json) | Navy and amber offer with services and totals |
| [invoice](../src/excel_examples/invoice.json) | Teal invoice with a separate breakdown |
| [budget](../src/excel_examples/budget.json) | Planned and actual costs with reversed traffic lights |
| [project](../src/excel_examples/project.json) | Milestones with a status dropdown and progress indicators |

For a reusable design, copy [Coffee.excel.json](../designs/templates/Coffee.excel.json) and save it under a new name ending in `.excel.json`. Use the [shared or personal library](design-library.md). Call `list_design_assets` for `excel_presets`, `excel_templates` and `font_families`. A personal file takes precedence over a shared file with the same name.

The JSON file contains layout fields only. An explicit setting on the request overrides the saved value. Remaining defaults come from the selected preset. Supported fields include `font_name`, `heading_font`, `font_size` (8–28 points), `max_width` (12–100), `gridlines`, `auto_filter`, and six-digit RGB values for `header_color`, `header_text_color`, `stripe_color` and `text_color`. The heading font defaults to the body family. Templates apply to every sheet. They contain no workbook data or references to other templates.

Custom TTF, OTF and Google Fonts use the same library as Word. XLSX references the family by name. Install it on the computer opening the file for the same appearance. PDF export uses the families available on the server for the current account. A missing font may be substituted.

## Arrange tables and style cells

The four linked examples are complete request bodies with synthetic data. Call `list_design_assets` with `{"excel_example":"budget"}` and adapt the returned `excel_example` before calling `generate_excel`. Replace all sample content including dates, tax rates, names, notes and amounts. Adjust ranges when changing row counts. Choosing only `layout.preset` applies the design without adding sample content.

Use `accent_color` and an ordered list of up to six `chart_colors` in a saved `.excel.json` corporate design or directly in `layout`. The accent controls section borders and the second chart color. Explicit palette entries take priority.

```json
{
  "file_name": "Review",
  "layout": {"preset": "budget", "accent_color": "0C766D"},
  "sheets": [{
    "name": "Sales",
    "start": "B4",
    "table_name": "Transactions",
    "headers": ["Item", "Net"],
    "rows": [["Tea", 5], ["Coffee", 8]],
    "tables": [{
      "start": "E4",
      "table_name": "Summary",
      "headers": ["Metric", "Value"],
      "rows": [["Net", {"formula": "SUM(C5:C6)"}]]
    }],
    "sections": [{"range": "B1:F2", "role": "title", "text": "Sales review"}],
    "styles": [{"range": "F5", "bold": true, "fill": "D3EFE9", "border": "bottom"}],
    "rules": [{"range": "C5:C6", "operator": "lessThan", "thresholds": [6], "fill": "FFEED6"}]
  }]
}
```

- A table starts at `start`, default A1. Its optional title occupies the first row. Add up to 15 native tables in `tables`, each with a unique `table_name`, its own start, headers, rows and optional column settings. Excel shares row heights and column widths across a sheet. The largest requested size wins. Each native table has its own filters. Automatic worksheet filters are disabled on multi-table sheets.
- Formulas resolve bracketed headers within their own table. Use worksheet coordinates for other tables. Keep each referenced rectangle inside a single data or totals area. Dashboard metrics and charts use the primary table. Existing multi-table files support fixed cell edits. Appending still requires a single eligible table at the bottom of its worksheet.
- Place up to 50 literal `sections` outside tables. Roles are `title`, `section` and `note`. A rectangle merges into a single label. Overlaps with other sections, titles, data or totals are rejected.
- Apply up to 100 `styles` in order. Use `font_name`, `font_size`, `bold`, `italic`, `color`, `fill`, `align`, `wrap`, `border` (all or bottom) and `border_color`. Style the top left cell of merged ranges. Column types control number formats.
- Add up to 50 `rules` using `lessThan`, `lessThanOrEqual`, `greaterThan`, `greaterThanOrEqual`, `equal`, `notEqual` or `between` with numeric `thresholds` and optional `fill` and `color`. Use two increasing thresholds for `between`, `arrows` or `traffic_lights`. Set `reverse` for lower-is-better icon sets. Percent thresholds use fractions.
- Stay within A1:IV10003 and 100,000 cells across the workbook, counting gaps from A1. Styles and rules must fit the occupied rectangle and cover at most 200,000 cells per sheet counting repetitions.

## Read an upload

> Which formula is in D2 on the Offer sheet, and is there a stored result?

Call `inspect_xlsx` directly with `file_id` and `file_name` to list worksheets, visibility, used ranges, tables, merged cells and the SHA-256 `source_version`. The used range spans stored cell records and can include styled blanks. Add an exact sheet name and an A1 rectangle to read cells.

```json
{"file_id":"upload-id","file_name":"Offer.xlsx","sheet":"Offer","range":"A2:D2"}
```

Cells are returned in row order. For a truncated page, repeat with the same range and `offset` set to `next_offset`. Restart if the source version changes. Dates formatted as numbers retain their serial value and the workbook's date system. Formula cells expose their stored expression and cached result separately. A shared formula follower may lack an expression. No formula is evaluated. A cache may be absent or stale.

The tool reads XLSX without uploading a copy. It handles up to 128 sheets and scans up to 250,000 stored cells across the overview or on the selected sheet. Request at most 1,000 cells per rectangle. The page budget for cell data is 192 KiB. The overview lists up to 100 tables and 100 merged ranges per sheet. For visual checks use `inspect_document`.

## Edit a copy

> In the uploaded offer, change the tea unit price to €5.10. Show me the affected amounts before saving a copy.

Read the relevant cells with `inspect_xlsx`. Use the original file ID, filename and returned SHA-256 version in the `body` of `edit_xlsx`. Replace the placeholder below with the actual version.

```json
{
  "file_id": "upload-id",
  "file_name": "Offer.xlsx",
  "expected_version": "<source_version>",
  "preview_only": true,
  "changes": [
    {"sheet": "Sales", "range": "C3", "values": [[5.1]]}
  ]
}
```

The preview creates no upload. Show the comparison, including recalculated cells. After approval, repeat the same request with `preview_only` set to false and the returned `preview_id`. Keep the original `file_id`, `file_name`, `expected_version` and `changes`. The preview echoes `expected_version`. The comparison's `result_version` identifies the proposed copy.

Choose the copy name with `output_name` when saving, for example `Offer_Revised.xlsx`. Adding or changing this field preserves the preview. The ID is bound to the account, source and edits. Restarting the process invalidates it. Request a fresh preview after a restart. The original remains intact.

For both range edits and appended rows, use YYYY-MM-DD for date-formatted cells. Dates are stored as serial numbers using the workbook date system. Use strings for text-formatted identifiers and numbers for generated numeric formats. Literal dropdowns require an exact option or null when blanks are allowed. Edits to cells with range-backed or formula-backed dropdowns are rejected.

The approval preview contains a change report. For an additional PDF-based check and PNG preview, set `quality_check` to true when applying the approved changes. This option leaves the approved layout intact.

Each rectangular range needs a matching matrix. A null clears a value. A string stays literal. A formula object such as `{"formula":"B3*C3"}` uses A1 references. To apply a cell's format without modifying values, use `{"sheet":"Sales","range":"C3:C4","copy_style_from":"C3"}`. Templates can be filled at known addresses. Inserting rows in the middle, deleting columns and automatic placeholder discovery are outside this tool.

The editor rewrites affected worksheet XML and checks the other package parts. For supported formulas it calculates a separate workbook built from validated expressions and literal inputs. Existing formulas are preserved unless targeted. Protected sheets, merged continuations and native table headers, totals and calculated columns restrict writes. Unsupported formulas, shared or array formulas, calculation chains, signed files, pivots and external data links can make a workbook read-only.

Use `compare_xlsx` with `before_id` and `after_id` to compare two saved files without uploading a copy. Reports include cell values, formulas, cached results, style IDs, number formats and changed package parts. Style IDs are local to each workbook. Check `truncated` before drawing conclusions. A report lists up to 100 cell differences within 128 KiB and 100 changed parts.

Edit and comparison support up to 32 sheets, 100,000 cells summed over rectangular dimensions and 4 MiB per parsed XML part. Edit up to 100 non-overlapping ranges with at most 1,000 cells total inside existing rows and columns.

## Append rows to a native table

Use `inspect_xlsx` to find the native table name, its range and `table_details`. Check the headings and current data before editing. For the offer above, use this `edit_xlsx` body to add a line for juice.

```json
{
  "file_id": "upload-id",
  "file_name": "Offer.xlsx",
  "expected_version": "<source_version>",
  "preview_only": true,
  "append_rows": {
    "sheet": "Sales",
    "table_name": "OfferItems",
    "rows": [["Juice", 2, 3.5, 0, null]]
  }
}
```

Provide one value per column, including null for each calculated column. Dates use YYYY-MM-DD in date-formatted columns. Use either `changes` or `append_rows` in one request. The preview's `table_expansion` reports the old and new ranges and adjusted formulas. Check the preview and apply it using the same approval steps above. The example moves the total to row 6 and increases it to €38.70.

The editor repeats styles from the last two data rows, translates relative calculated-column references, extends the filter and moves a native totals row. A1 ranges that span all data rows expand, including references on other sheets. Direct references to totals follow them. Partial data ranges stay fixed. Only supported formulas can be recalculated.

Append at most 1,000 new cells in a single native table at the bottom of its worksheet. The table must have at least one data row. Linked dashboard charts, whole-column highlights and literal dropdowns created by the generator expand with the table. Content below the table, drawings on the data sheet, unsupported ranges, chart caches, active filters and sort settings may prevent expansion.

## Linked dashboards

Use the following `generate_excel` body for a summary page followed by the editable source table.

```json
{
  "file_name": "Quarter",
  "layout": {"preset": "modern"},
  "dashboard": {
    "title": "First quarter",
    "source_sheet": "Monthly",
    "metrics": [
      {"label": "Revenue", "column": "Revenue", "aggregate": "sum"},
      {"label": "Costs", "column": "Costs", "aggregate": "sum"},
      {"label": "Profit", "column": "Profit", "aggregate": "sum"}
    ],
    "charts": [
      {"type": "column", "title": "Revenue and costs", "category": "Month", "series": ["Revenue", "Costs"]},
      {"type": "line", "title": "Monthly profit", "category": "Month", "series": ["Profit"]}
    ]
  },
  "sheets": [{
    "name": "Monthly",
    "table_name": "MonthlyResults",
    "headers": ["Month", "Revenue", "Costs", "Profit"],
    "columns": {
      "Revenue": {"type": "currency", "highlight": "data_bar"},
      "Costs": {"type": "currency"},
      "Profit": {"type": "currency", "formula": "[Revenue]-[Costs]", "highlight": "negative", "total": "sum"}
    },
    "rows": [["Jan", 12000, 8000, null], ["Feb", 15500, 8500, null], ["Mar", 14300, 7600, null]]
  }]
}
```

Line and column charts place category labels below the plot. Date categories with distinct months use short month and year labels.

The optional dashboard is the first worksheet and counts toward the workbook limits. Its default name is Dashboard. Use up to four metrics and one or two native charts. Metrics use sum, average, count, min or max over all data rows, including filtered rows. Each chart uses the source rows in their original order, excluding totals. Pre-aggregate repeated categories if needed. Bar, column and line charts accept one to four numeric series and up to 1,000 rows. Pie charts accept one series and up to 12 rows. Inspect the chart titles and linked ranges with `inspect_xlsx`. The overview lists up to 12 charts per sheet and eight series per chart.

Use `highlight` on a numeric column for `negative`, `data_bar` or `color_scale`. Use `choices` on a text input column for a dropdown, for example `{"type":"text","choices":["North","South"]}`. Keep the list to 50 distinct labels and at most 253 characters including separators. Omit commas, double quotes and semicolons inside labels.

## Analyze an upload

Inspect the headings and then call `analyze_xlsx` with a `body` like this.

```json
{
  "file_id": "upload-id",
  "sheet": "Orders",
  "range": "A1:F301",
  "column": "Revenue",
  "group_by": "Order date",
  "by_month": true,
  "filters": {"Region": "North"}
}
```

The rectangle starts with unique text headings and excludes totals. Filters use exact equality and all conditions must match. Hidden rows are included. Excel dates and ISO dates can be grouped by month. Omit grouping for a single summary. Each group reports numeric count, sum, mean, minimum, maximum, missing values and non-numeric inputs. Zero counts as a number. Groups without numeric values return null aggregates. Missing formula results stop analysis. Stored values can be stale and are reported separately.

The tool rejects native totals and direct SUBTOTAL formulas spanning earlier rows in the selected data. For a final SUBTOTAL over earlier rows in the same column it suggests a smaller range. Check for other summary rows manually.

Analysis streams one worksheet and keeps the selected rectangle of up to 100,000 cells. The scan allows up to 250,000 explicit cells, 100 tables and 20 seconds. The 4 MiB limit still applies to parsed metadata parts. Archive limits remain in effect. Use up to eight filters and 100 groups. The result includes the sheet, range, version, rows scanned and rows matched. This tool creates no upload.
