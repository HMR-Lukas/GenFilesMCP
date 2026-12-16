# GenFiles MCP Server

Generate Word, Excel, PowerPoint and Markdown files from Open WebUI. This fork also supports editing existing Word documents, filling templates and exporting Office files to PDF.

## Quick start

Run the [published Docker image](docs/installation.md#deployment-without-source-mounts) on a shared Docker network with Open WebUI.

```sh
docker compose up -d
```

For local development, follow the [network and build instructions](docs/installation.md#installation).

Connect Open WebUI to `http://genfiles-mcp:8016/mcp` using Streamable HTTP and the active user's session. Follow the [Open WebUI configuration guide](docs/installation.md#open-webui-api-configuration) to enable the tools.

For a first test, upload the [quotation template](example/word/Angebot-Vorlage.docx) and ask the assistant to list its placeholders.

## Resources

- [Documentation](docs/README.md) covers installation, design assets, document editing and PDF export.
- [Examples](example/README.md) include sample files and Open WebUI prompts.
- [Operating limits](docs/safe-operation.md) describe supported inputs and access controls.

## Project

Based on [Baronco/GenFilesMCP](https://github.com/Baronco/GenFilesMCP). See the [MIT license](LICENSE.md).
