# Reusable designs and fonts

## Shared library

With Docker Compose, put files in these folders next to `docker-compose.yml`.

| Folder | Files | How to select them |
| --- | --- | --- |
| [designs/templates](../designs/templates/) | Word design references (.docx) or layout settings (.json) | Exact filename in `layout.template_name` |
| [designs/templates](../designs/templates/) | [Excel designs](excel.md) ending in .excel.json | Exact filename from `excel_templates` in `layout.template_name` |
| [designs/templates](../designs/templates/) | [PowerPoint masters and layouts](powerpoint.md) from .pptx or .potx | Exact filename from `powerpoint_templates` in `layout.template_name` |
| [designs/fonts](../designs/fonts/) | TrueType (.ttf) or OpenType (.otf) | Internal family name in `layout.font_name` or `layout.heading_font` |

To keep designs outside the checkout, set `GENFILES_DESIGN_DIR` to an absolute host directory containing `templates` and `fonts`. For example, on Windows use `GENFILES_DESIGN_DIR=C:/GenFiles/designs`. Apply configuration changes with `docker compose up -d --build` using your usual Compose files.

The container reads the shared folders through a read-only mount. Add or replace files on the host without rebuilding. Keep templates directly in `templates` and use short, plain filenames such as `Brand 2026.docx`. Copy [Coffee.json](../designs/templates/Coffee.json) or [Coffee.excel.json](../designs/templates/Coffee.excel.json) to a new name before editing. Both samples are tracked by Git. Other files in these two folders are ignored by default.

Call `list_design_assets` to see filenames, presets, available PDF font families and whether personal storage is active. If Open WebUI cached the tool list, reconnect the MCP server and start a fresh chat.

## Office brand profiles

A single [Coffee.brand.json](../designs/templates/Coffee.brand.json) works with Word, PowerPoint and Excel. Set `layout.brand_name` to an exact filename from `list_design_assets.brands`. A personal profile takes precedence over a shared one. Keep shared profiles in the same `templates` folder as other designs.

To save a personal profile in Open WebUI, explicitly request a new brand and optionally attach a PNG or JPEG logo. The assistant calls `save_design_asset` with the following arguments. Omit `logo_file_id` for a text-only brand.

```json
{
  "file_name": "Studio.brand.json",
  "brand": {
    "font_name": "Carlito",
    "heading_font": "Caladea",
    "accent_color": "#784128",
    "text_color": "#382E28",
    "chart_colors": ["#784128", "#216D66", "#BE8338"]
  },
  "logo_file_id": "uploaded-file-id"
}
```

The stored JSON contains the fields inside `brand` and an optional `logo_base64` field. Logos are stored locally as PNG. Use a PNG or JPEG of at most 2 MiB and four megapixels. Remote logo URLs and cross-file references are unsupported. To share the same profile manually, place the JSON with its optional base64 image in the shared folder. Install the selected font families separately.

- Word uses the two fonts, text and accent colors, and the logo on an existing cover or title block. An explicit cover logo takes priority.
- PowerPoint uses the profile on new slides. The logo sits in the lower right. Chart palettes can have up to eight colors. The first six become native theme accents on new decks.
- Excel uses the two fonts, colors and the first six chart colors. To reserve room for the logo, start a simple table at A4 or below. Only the first eligible worksheet receives the logo. Dashboards, sections and sheets with multiple tables keep their existing content positions.

Explicit settings override the same fields in a brand. Use `layout.template_name` separately for a format-specific design. A dark PowerPoint background can trigger a readable fallback for inherited text colors.

## Personal library

Use streamable HTTP with the caller's Open WebUI authorization header. HTTP requires a user session. Single-user stdio supports shared assets only. Personal assets belong to the verified account, across chats. A personal template with the same filename takes precedence over a shared one.

Ask the assistant to save a trusted chat attachment. The assistant looks up the file with `chat_context` and calls `save_design_asset` with `file_id` and `file_name`. The limit is 16 MiB per file. Existing files are preserved. Use a new filename for a revision. If your Open WebUI configuration blocks font uploads, use the shared folder.

To install a [Google Fonts](https://developers.google.com/fonts/docs/css2) family, call `save_design_asset` with only `{"google_font":"Open Sans"}`. The server requests regular, bold, italic and bold italic, falling back to fewer styles if necessary. It accepts compatible TTF responses from fonts.gstatic.com. If a family is unavailable, supply the individual TTF or OTF files. Google receives the family query. Document text and Open WebUI credentials stay out of these requests. Saved fonts work offline for subsequent exports. Check the font license for your intended use.

The Compose volume `design-library` at `/home/app/.genfiles` stores personal files, including the complete uploaded DOCX. Back up this volume alongside the shared directory. Removing the volume with `docker compose down -v` erases personal assets. Use blank reference documents without confidential material. Account filtering applies to the library tools and PDF conversion.

### Personal inventory and deletion

Ask the assistant to show your personal files and storage usage. The default limit per account is 128 MiB and 256 files. Set DESIGN_QUOTA_MIB in the Compose environment to change the byte budget. Each font face counts as one file. Existing files are retained if you lower the quota.

Use the asset_id from personal.files with delete_design_asset to preview a single deletion. Confirm the filename with the user, then send the same asset_id, the returned preview_id and confirm=true within five minutes. This removes the personal copy only. A preview is scoped to one account and file version. Configure client-side tool approval for deletion because an MCP parameter cannot prove human consent. Removing a font can change future PDF layout.

### Download security

For PowerPoint, use a trusted public HTTPS direct link as `template_url` with a plain `file_name` ending in .pptx or .potx. The server validates public addresses at each redirect and sends no Open WebUI credentials to the site. The personal library stores the original file including sample slides and notes. For one-time use, supply the URL in the generator's layout instead.

The font downloader accepts only the Google Fonts CSS endpoint and versioned TTF paths on fonts.gstatic.com. Direct TLS connections verify hostnames and require a chain to a bundled [Google Trust Services](https://pki.goog/repository/) root matching an approved SHA-256 fingerprint. Redirects, proxy settings and additional local trust roots are ignored. TLS inspection or a change of trust anchors can block downloads. Review new fingerprints before updating the allowlist. Use a trusted local font if direct access is unavailable.

The Docker image runs OpenType Sanitizer on new font uploads and downloads before checking their family with fontconfig. Existing library files and administrator-provided shared fonts are outside that check. Only use trusted files. On non-Docker installations, install `opentype-sanitizer` and `fontconfig` for these operations.

## Applying a design

A JSON template contains only [Word layout fields](word-layout.md). It cannot reference another template. Explicit layout fields override the JSON settings, which override the preset. A DOCX reference supplies styles, page settings and supported header and footer content. For a one-time uploaded reference use `template_file_id` instead of `template_name`.

```json
{
  "file_name": "Coffee",
  "include_cover": false,
  "layout": {
    "template_name": "Coffee.json",
    "font_name": "Open Sans",
    "heading_font": "Open Sans"
  },
  "document_elements": [
    {"header": {"level": 1, "text": "Seasonal coffee"}},
    {"paragraph": {"text": "Ask about our current single-origin selection."}}
  ],
  "output_format": "both"
}
```

DOCX files reference fonts by name. Install the same fonts on the computer running Word for matching typography. LibreOffice uses the shared and account-specific fonts during PDF export. Missing families or styles can cause substitution.

## Try it in Open WebUI

> List my templates and fonts. Install Open Sans from Google Fonts if missing. Use Coffee.json and Open Sans for both headings and body text. Create a one-page coffee menu with a three-column price table, no cover. Return Word and PDF files.

> Save the attached Brand.docx as my personal design template and the attached Brand-Regular.ttf as a reusable font. Tell me the template filename and font family I should use in future chats.
