# Structured generation and operating limits

## Updating an existing installation

Run `docker compose up -d --build` with the same project and Compose files as before. Keep the existing design volume. For this repository's development setup use `docker compose -f docker-compose.yml -f compose.dev.yaml up -d --build`. Refresh the MCP tool connection in Open WebUI if its tool schemas are cached.

Use a separate Open WebUI **Session Token** per user for streamable HTTP. Every tool call verifies the token with Open WebUI before processing. Discovery of tool names and schemas remains available without a token. File access follows the caller's Open WebUI permissions, including access to shared files. The HTTP server refuses a configured `OWUI_API_KEY`. Stdio requires a dedicated key and represents a single account without personal asset management. Keep the Docker network private. Use TLS across hosts and protect the proxy with request size and rate limits.

The server no longer accepts model-generated Python. The old `ENABLE_WORD_ELEMENT_FILLING` flag has no effect. Structured Word, DOCX editing and review, templates, personal fonts and Office PDF export remain available. Existing calls with `python_script` must be migrated. Model-written code is never evaluated by the generation tools.

## Generator examples

Use the following values inside the MCP tool's `body` argument. For Word use [structured Word layouts](word-layout.md). For Excel, PowerPoint and Word choose `original`, `pdf` or `both`.

### generate_excel

```json
{"file_name":"Menu","sheets":[{"name":"Coffee","headers":["Drink","Price"],"rows":[["Espresso",2.8],["Latte",3.5]]}],"output_format":"both"}
```

Each sheet has one header row. Values can be text, numbers, booleans, null or explicit numeric formula objects. Formula-like text stays literal. Supply integers longer than 15 digits as text. The generator supports up to 32 sheets, 256 columns and 10,000 data rows per sheet, with 100,000 cells per workbook. See [Excel](excel.md) for calculated columns, totals, workbook designs and read-only inspection. Charts are outside this interface.

### generate_powerpoint

```json
{"file_name":"Menu","slides":[{"title":"Our menu"},{"title":"Drinks","bullets":["Espresso","Latte"]}]}
```

Use up to 100 editable title or bullet slides. Keep text short. The generator does not automatically fit long bullets, create diagrams or apply a custom master.

### generate_markdown

```json
{"file_name":"Menu","content":"# Drinks\n\n- Espresso\n- Latte"}
```

Markdown is saved as UTF-8. Review untrusted links and embedded HTML before publishing files.

## Limits and isolation

| Scope | Defaults |
| --- | --- |
| Compose service | 2 CPUs, 1536 MiB RAM, 192 processes, read-only root filesystem, 512 MiB temporary filesystem, dropped capabilities, no privilege escalation |
| MCP calls | Four simultaneous calls per server process. Tool arguments are limited to 2 MiB after protocol decoding. |
| Office inputs | 32 MiB download, 64 MiB uncompressed, 2048 archive entries. Reject encrypted archives, known VBA project parts and ActiveX folders. |
| Output | 32 MiB per uploaded file. If both outputs were requested, check each result separately. |
| Word creation | 1000 elements, 20,000 cells, 63 columns per table, 24 inline images. External images must use public HTTPS URLs. Web downloads are limited to 10 MiB each and raster images to 25 megapixels each. |
| PDF | One conversion at a time with a 30-second admission timeout and a 90-second conversion timeout. The Docker LibreOffice child uses its own profile, a minimal environment and a seccomp rule allowing only local Unix sockets. |
| [Personal library](design-library.md) | 16 MiB per incoming file, 256 files and 128 MiB total per account by default. Change `DESIGN_QUOTA_MIB` in the Compose project's .env. |

Use one MCP process per design volume. Quota locks and deletion previews are process-local. Confirm destructive calls in the client. A preview token is not proof of a user's consent. Back up the design volume and the shared design folder.

The PDF process shares the container filesystem and service identity. Its network restriction applies in the supplied Docker image. Standalone Python deployments need their own process isolation. File checks are bounded format checks, not malware scanning. Use separate deployments for mutually untrusted tenants. Test account permissions, backup restoration and resource sizing in the target environment before a shared rollout.

Run the suite inside the development container with `docker exec gen_files_mcp /app/.venv/bin/python -m unittest discover -s tests`.
