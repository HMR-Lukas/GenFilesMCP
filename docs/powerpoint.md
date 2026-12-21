# PowerPoint

Use `generate_powerpoint` to create an editable PPTX. In Open WebUI, describe the audience, main point and desired output. You can attach a presentation to use its design.

> Prepare a seven-slide briefing for the sales team. Use the attached figures, show monthly orders in an editable chart and finish with three next steps. Include speaker notes, check the layout and return PowerPoint and PDF files.

## Create a presentation

Pass a `body` with `file_name` and 1–100 `slides`. Each slide needs a `title`. Use `subtitle` for a cover, `text` for paragraphs or `bullets` for a list. A single image, table or chart can accompany text. Set `visual_side` to `left` or `right` to control placement. Use `notes` for speaker notes.

```json
{
  "file_name": "Sales",
  "output_format": "both",
  "quality_check": true,
  "layout": {"preset": "corporate", "slide_numbers": true},
  "slides": [
    {"title": "Quarterly sales", "subtitle": "Illustrative data"},
    {
      "title": "Orders rose from 120 to 180",
      "chart": {
        "kind": "column",
        "categories": ["April", "May", "June"],
        "series": [{"name": "Orders", "values": [120, 150, 180]}],
        "show_values": true
      }
    }
  ]
}
```

The default adaptive layout selects a composition and splits dense content across slides. Allow space for `layout.footer`, `layout.logo` and `layout.slide_numbers`. Choose `layout.preset` for a built-in theme or `layout.brand_name` for a [saved brand](design-library.md#office-brand-profiles).

### Plan a talk

Call `plan_powerpoint_story` with a `slide_count` and a `story` containing `audience`, `goal`, `duration_minutes`, `language` (`de` or `en`) and `arc` (`decision`, `pitch`, `briefing` or `training`). The tool returns an outline without creating a file. Send the same `story` with the completed slides to `generate_powerpoint`.

Story mode can replace generic titles with chart or KPI values. Use `takeaway` to supply a factual headline and `story_role` to override a slide's role. Omit story mode for exact title wording. The generator recalculates speaking time after pagination. Missing notes receive speaking cues unless `story.speaker_notes` is false. Review notes for internal information before sharing.

### Structured slides and navigation

Set `kind` and provide `items` with a `label` and optional `text`. Keep labels concise. Use a section divider with just a title and optional subtitle.

| Slide kind | Content |
| --- | --- |
| `agenda`, `section` | 2–8 topics or a section divider |
| `kpi` | 1–4 items with a string `value`. An adaptive slide without a template can also include a chart. |
| `timeline`, `roadmap`, `process` | 2–6 milestones or steps |
| `comparison`, `swot`, `summary` | Two options, four SWOT fields or 1–5 key points |
| `org_chart`, `decision_tree` | A root followed by children. Each child references an earlier item by one-based `parent`. |
| `flowchart`, `funnel`, `pyramid` | A sequence of steps or stages |

For clickable navigation, use `{"kind":"agenda","title":"Overview","auto_agenda":true}` and 2–8 section dividers with titles up to 50 characters. For manual entries, set `target_slide` to the one-based position in the input list. The generator adjusts targets for automatic pagination.

### Tables and charts

Tables use `headers` and matching `rows`. Up to eight columns and 100 data rows are supported. Set `column_weights` and `column_alignments` per column. Long tables repeat headers. Use `rows_per_slide` to set a maximum of 1–10 rows.

Charts use `categories` and matching numeric `series`. Supported kinds are `column`, `bar`, `line`, `pie`, `doughnut`, `stacked_column`, `stacked_bar`, `area`, `stacked_area` and `radar`. Use one nonnegative series for pie or doughnut charts. The PPTX contains an editable workbook.

### Images and icons

Use `image` for one picture, `images` for a gallery of 2–6 pictures or `background_image` for a full-slide background. Choose one source per picture.

- Use an uploaded file `id` from [chat attachments](installation.md#chat-attachments-over-mcp) or a public HTTPS `url`.
- Use `list_powerpoint_media` to find local `icon` names and check available providers.
- Set `fit` to `contain` for the whole picture or `cover` for a filled frame. A normalized `focus` pair controls the crop. Add `alt_text`, `caption` and `credit` as needed.
- Sources appear in notes. Set `layout.image_credits` to add visible credit slides. Verify usage rights before sharing.

External search and image generation are off by default. To enable `search`, set `GENFILES_PHOTO_PROVIDER` to `openverse` or `pexels` and provide `GENFILES_PEXELS_KEY` for Pexels. To enable `prompt`, configure `GENFILES_IMAGE_MODEL` and `GENFILES_IMAGE_API_KEY`. These settings apply to all users. External providers receive the submitted queries and may charge for use. Keep sensitive content out of requests. Direct image URLs work independently of these providers.

### Free positioning

Set `kind` to `canvas` and supply 1–60 `elements` with unique IDs. Use `x`, `y`, `w` and `h` as percentages of the slide, measured from the top left. Add a `title` element to display the slide title. Canvas slides keep their specified positions and do not paginate.

- Use `text`, `rectangle`, `rounded`, `ellipse`, `diamond`, `chevron` or `arrow`. Set `fill`, `stroke` and `color` as six hexadecimal digits, and `size` in points.
- Use `image`, `chart` or `table` with a matching nested object. A canvas supports six such elements in total and up to ten data rows per table.
- Lower `layer` values appear behind higher ones. Give at least two elements the same `group` and layer to make a native PowerPoint group.
- A `connector` uses `start` and `end` IDs instead of coordinates. Keep both shapes and the connector in the same group or all ungrouped. Choose `straight`, `elbow` or `curve` for `path`.

## Use a template

Inspect a trusted PPTX or POTX with `inspect_powerpoint_template`. Use `layout.template_file_id` for an upload, `template_name` for a [saved design](design-library.md) or `template_url` for a public HTTPS file. Omit preset and brand overrides when matching the original design.

The tool returns master layouts and design hints from up to 100 sample slides. Select `layout_name` or a one-based `sample_slide` to override automatic selection. Use `layout.template_mode="master"` to ignore sample styling. Reusing sample background images requires `layout.sample_backgrounds=true`.

Sample text and notes are removed. Check logos, master graphics and background images before sharing. A matched layout does not guarantee identical styling. Complex groups, animations and effects are not reconstructed from samples.

## Edit a copy

1. Call `analyze_powerpoint` with the file ID. Inspect the returned `source_version`, slide numbers, object IDs and text runs.
2. Call `edit_powerpoint` with the version as `expected_version`, a new file name and the desired `changes`. Preview the changes first. Slide positions start at one and reflect earlier operations.
3. Review `comparison`. Submit the same plan with the returned `preview_id` and `preview_only: false` to save a copy.

Supported operations include `add`, `move`, `duplicate`, `delete`, `text`, `notes`, `picture`, `cell` and `chart`. Replacing chart data rebuilds the embedded workbook. Additional workbook sheets, formulas and custom formatting are lost. Linked slide targets must be unlinked before deletion.

## Quality checks

Set `quality_check: true` to check the rendered PDF and the PPTX. The report includes layout warnings and, when applicable, template matching and speaking time. Set `repair_layout: false` to preserve exact positioning, typography and colors. Existing presentations require explicit opt-in for repairs.

The local Open XML SDK reports `schema.status` as `valid`, `invalid` or `unavailable`. Check the reported parts and XML paths for invalid files. Desktop rendering depends on installed fonts and Office version. The PDF comparison covers up to 60 pages. The schema check covers the whole package.

Docker includes the validator. Outside Docker, run `dotnet publish office-validator/OfficeValidator.csproj -c Release` with the .NET 10 SDK. See [quality reports](quality-checks.md) for limitations and [PDF export](usage.md#pdf-export) for output options.
