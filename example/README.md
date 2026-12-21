# Examples for Open WebUI

Use the prompts below in a saved chat with GenFiles enabled. Attach a file only when the example calls for one.

## Fill a Word template

Upload the [quotation template](word/Angebot-Vorlage.docx). It contains a repeating row for line items.

> Fill the attached German quotation for Cafe Morgenrot. Use number A-2026-042, dated 15 December 2026 and valid through 15 January 2027. Quote 5 bags of Espresso Classico at EUR 24 each and 4 bags of Hausmischung at EUR 20 each. Calculate each line total and the net total. Keep the existing layout and return Word and PDF copies.

Check for two item rows and a net total of EUR 200. See the [tool request and field syntax](../docs/word-advanced.md) for a three-item variation.

## Create a sales report

Use [the report request](word/report.json) with `generate_word_structured` for a one-page German example with an editable column chart, a price list and a takeaway. See [Word report settings](../docs/word-layout.md#reports-with-editable-charts).

## Generate a coffee menu

> Create a one-page coffee menu with five roasts, tasting notes and right-aligned prices. Alternate row colors. Include a header and footer and return Word and PDF copies.

For a reproducible layout, pass [the coffee menu JSON](word/word-layout.json) as the `body` of `generate_word_structured`. The JSON contains a complete request including the document text.

## Review a Word file

Upload the [original summary](word/review/summary.docx) and try the [review prompt](../docs/usage.md#review-a-word-document). Compare the [annotated copy](word/review/summary-reviewed.docx). The [source article](word/review/source.pdf) and [original summarization prompt](word/review/prompt.md) provide context.

## Excel and PowerPoint

The [decision story](powerpoint/story.json) uses a German eight-minute brief with seven slides, speaker notes and a final decision. For an outline first, pass its story object and slide_count=7 to plan_powerpoint_story.

The [free layout example](powerpoint/canvas.json) combines editable grouped shapes, connectors and a chart. Coordinates are percentages of slide width and height.

The [interactive agenda](powerpoint/agenda.json) links to three section slides automatically. Open the slide show and click a number or heading on slide 2.

For the [template report](powerpoint/template-report.json), upload a trusted PPTX or POTX, replace `UPLOAD_ID` with its file ID from `chat_context` and call `generate_powerpoint`. Inspect the template first to review the available sample designs.

Use the [infographic sales report](powerpoint/infographics.json) with `generate_powerpoint` to try editable organization charts, flowcharts, decision trees, sales funnels, pyramids and native charts with embedded data.

The [mountain photography request](powerpoint/media.json) uses public HTTPS photos, offline SVG icons, masks, gradients and credits. It requires internet access for the photos. No provider key is needed.

The [adaptive PowerPoint example](powerpoint/adaptive.json) combines KPIs with an editable chart, a single highlighted number and a three-part summary. Send it as the body of `generate_powerpoint`.

Use the [six-slide sales report](powerpoint/report.json) as the body of `generate_powerpoint`. It uses fictional data, editable charts and a table. It requests both PPTX and PDF with a layout check.

Try the [workbook and presentation prompts](../docs/usage.md#create-a-workbook-or-presentation). These earlier outputs are available for reference.

- [Excel temperature series](excel/Cartagena_Temperature_Timeseries.xlsx)
- [PowerPoint presentation](powerpoint/Anolaima_Arcesio_Bermudez_1969.pptx)

## More resources

- [Optional Open WebUI system prompt](openwebui/system-prompt.md)
- [Historical model comparison and manual PDF exports](archive/gradient-descent/README.md)
- [Documentation](../docs/README.md)
