# GenFiles MCP Server

Generate Word, Excel, PowerPoint and Markdown files from Open WebUI. This fork also supports editing existing Word documents, filling templates and exporting Office files to PDF.

## Quick start

Build from this checkout to use the features in this fork. The development configuration expects Open WebUI at `open-webui:8080` on the external Docker network `genfiles-dev`. See [network setup and installation](docs/installation.md#installation) for the initial setup.

```sh
docker compose -f docker-compose.yml -f compose.dev.yaml up -d --build
```

Connect Open WebUI to `http://genfiles-mcp:8016/mcp` using Streamable HTTP and the active user's session. Follow the [Open WebUI configuration guide](docs/installation.md#open-webui-api-configuration) to enable the tools.

For a first test, upload the [quotation template](example/Angebot-Vorlage.docx) and ask the assistant to list its placeholders.

## Guides

| Task | Documentation |
| --- | --- |
| Set up the server | [Installation](docs/installation.md) and [operating limits](docs/safe-operation.md) |
| Work with files in chat | [Attachments](docs/installation.md#chat-attachments-over-mcp) and [usage examples](docs/usage.md) |
| Design Word documents | [Page layout and covers](docs/word-layout.md), [tables](docs/tables.md), [templates and fonts](docs/design-library.md) |
| Update existing Word files | [Edit text and cells](docs/usage.md#edit-a-word-document), [preview changes and compare versions](docs/word-versions.md) |
| Fill templates and track changes | [Placeholders, revisions, sections and watermarks](docs/word-advanced.md) |
| Deliver final files | [PDF export](docs/usage.md#pdf-export) and [quality checks](docs/quality-checks.md) |

## Examples of Generated Files 📄

### DOCX Files 📝

- **Template-based generation**: The LLM defines the structure, and the backend builds the document (best results with Claude Haiku 4.5 and Kimi K2.5, 5.0/5).

<p align="center">
  <img src="img/NewDocxGen.png" alt="DOCX Example" />
</p>

- **Reviewer Mode**: Add comments for grammar and idea enhancements.

<p align="center">
  <img src="img/docxcomments.png" alt="Reviewer Mode Result Example" />
</p>

### PPTX Files 📊

The latest GPT models can generate PowerPoint files with good structure and formatting. You can try gpt-5.2 or gpt-5.4 for best style and formatting results.

<p align="center">
  <img src="img/powerpoint2.png" alt="PPTX Example" />
</p>

Example using gpt 5.4:

<p align="center">
  <img src="img/powerpoint3.png" alt="PPTX Example Using GPT 5.4" />
</p>

### XLSX Files 📈

The server can generate Excel files with multiple sheets, tables, and charts. The quality of formatting and structure depends on the model used, with the latest GPT models producing the best results.

<p align="center">
  <img src="img/excel2.png" alt="XLSX Example" />
</p>

Example using gpt 5.4:

<p align="center">
  <img src="img/excel3.png" alt="XLSX Example Using GPT 5.4" />
</p>

## Project

Based on [Baronco/GenFilesMCP](https://github.com/Baronco/GenFilesMCP). See the [MIT license](LICENSE.md).
