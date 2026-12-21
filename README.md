# GenFiles MCP Server

Create, review and edit Office files from Open WebUI. GenFiles returns editable documents and optional PDF exports as chat attachments. The server accepts structured tool inputs and runs locally in Docker.

| Format | What you can do |
| --- | --- |
| [Word](docs/word-layout.md) | Create reports, fill templates, format tables and review changes |
| [Excel](docs/excel.md) | Build workbooks, analyze uploads and update dashboards |
| [PowerPoint](docs/powerpoint.md) | Plan presentations, reuse templates, create editable charts and check layouts |
| [Markdown](docs/safe-operation.md#generate_markdown) | Save Markdown content as a downloadable file |

## Quick start

1. Connect Open WebUI and GenFiles to a shared Docker network. Copy [`.env.example`](.env.example) to `.env` and adjust `OWUI_URL` and network settings if needed.
2. Run `docker compose up -d` for the published image, or [build the checked-out source](docs/installation.md#local-development).
3. In Open WebUI, add `http://genfiles-mcp:8016/mcp` as a Streamable HTTP connection with **Session Token** authentication. Enable native tool calling for the model.

> Create a one-page Word report with a price table for five products. Return the editable document and a PDF.

See [installation and attachments](docs/installation.md), [all guides](docs/README.md) and [operating limits](docs/safe-operation.md).

Based on [Baronco/GenFilesMCP](https://github.com/Baronco/GenFilesMCP). Released under the [MIT license](LICENSE.md).
