# Installation

Use Docker Compose with Streamable HTTP for individual Open WebUI accounts. This mode supports the active user's uploads and personal design library. [MCPO with stdio](#stdio-through-mcpo) runs under a single service identity.

## Installation with Docker Compose

GenFiles needs a private network shared with Open WebUI. The supplied [Compose file](../docker-compose.yml) uses `http://open-webui:8080` for `OWUI_URL` and does not publish a host port.

### Environment settings

The defaults work without an environment file. To customize them, copy [`.env.example`](../.env.example) to `.env` in the repository root. Keep the file private. Compose reads it automatically. After an edit, run `up -d` again with the same Compose files so the service picks up the changes.

```sh
cp .env.example .env
```

In PowerShell use `Copy-Item .env.example .env`. Skip the copy if you already have an `.env` file. Set `OWUI_URL` to the internal Open WebUI address without a trailing slash. If you change `PORT`, update the connection URL in Open WebUI as well.

### Deployment without source mounts

By default, Compose manages the project network. For separate projects, attach both services to the same existing network. Set these two entries in `.env`, replacing `genfiles` with that network's name.

```dotenv
GENFILES_NETWORK=genfiles
GENFILES_NETWORK_EXTERNAL=true
```

From the repository root, run `docker compose up -d --wait` to pull `ghcr.io/hmr-lukas/genfilesmcp:latest` and wait for the internal port to accept connections. Set `GENFILES_IMAGE` to pin another published tag or digest. For private packages, sign in with `docker login ghcr.io` first.

Keep the `design-library` volume when updating. It stores personal assets. Shared designs are mounted read-only from `./designs` or `GENFILES_DESIGN_DIR`.

The published image changes when a maintainer runs **Actions → Publish Docker image**. For the latest source changes, use the development build below.

### Local development

The [development override](../compose.dev.yaml) builds the checked-out source and mounts the code and tests read-only. It always uses an external network, defaulting to `genfiles-dev`. If you set `GENFILES_NETWORK`, substitute that name in the commands below.

Create the network and attach the existing Open WebUI container once, skipping any step already completed. Replace `open-webui` with the actual container name if needed and ensure it has the network alias used in `OWUI_URL`.

```sh
docker network create genfiles-dev
docker network connect genfiles-dev open-webui
```

Start the service and run the test suite from the repository root.

```sh
docker compose -f docker-compose.yml -f compose.dev.yaml up -d --build
docker compose -f docker-compose.yml -f compose.dev.yaml exec -T genfiles-mcp /app/.venv/bin/python -m unittest discover -s tests
```

Restart `genfiles-mcp` after changing mounted Python or prompt files. Rebuild after changes to dependencies, the Office validator or Dockerfile.

## Connect Open WebUI

1. Set a finite JWT expiration in Open WebUI, for example four hours.
2. In **External Tools**, add a Streamable HTTP MCP connection to `http://genfiles-mcp:8016/mcp`.
3. Select **Session Token** authentication. Leave `OWUI_API_KEY` unset for HTTP.
4. Save the connection, refresh its tools and enable native tool calling for the model.
5. In a saved chat, ask for a short Word document and PDF. Check that you can download both files.

### Chat attachments over MCP

If Open WebUI already forwards the chat ID, no extra header is needed. Otherwise add this header once in the connection settings on a version supporting [header forwarding](https://docs.openwebui.com/reference/env-configuration/#forward_session_info_header_chat_id).

```json
{"X-OpenWebUI-Chat-Id": "{{CHAT_ID}}"}
```

Open WebUI substitutes the current chat ID. Attach a file in a saved chat and ask the model to list uploads using `chat_context`. It returns names and IDs from the active branch, newest first. Temporary chats and inline images without stored IDs are unsupported. Disable any duplicate workspace tool.

## Configuration

Configure the following options in `.env`. Compose fixes `MCP_TRANSPORT` to HTTP and keeps PDF processing offline. See the [design library](design-library.md) and [PowerPoint media settings](powerpoint.md#images-and-icons) for additional options.

| Variable | Purpose |
| --- | --- |
| `MCP_TRANSPORT` | Defaults to `streamable-http`. Use `stdio` for MCPO. |
| `OWUI_URL` | Open WebUI base address reachable by the server |
| `PORT` | Internal MCP port, set to `8016` in Compose |
| `ENABLE_CREATE_KNOWLEDGE` | Set to `true` to store generated or reviewed files in a knowledge collection. Defaults to `false`. |
| `KNOWLEDGE_COLLECTION_NAME` | Collection name, default `My Generated Files` |
| `REVIEWER_AI_ASSISTANT_NAME` | Author of Word review comments |
| `DESIGN_QUOTA_MIB` | Storage per verified account, default 128 MiB |

## Stdio through MCPO

Use [MCPO](https://github.com/open-webui/mcpo) when a shared service identity is appropriate. Everyone using that connection acts through the same Open WebUI account. Use HTTP for per-user permissions and personal assets.

1. Install this fork in the MCPO environment and use the installed `genfilesmcp` command. Install LibreOffice and Poppler there for PDF exports and checks. The [Office schema check](powerpoint.md#quality-checks) also needs the local validator.
2. Create a dedicated service account and restrict its API key to `/api/v1/auths`, `/api/v1/files`, `/api/v1/knowledge` and `/api/v1/knowledge/search`.
3. Provide the key privately as `OWUI_API_KEY`. Set `MCP_TRANSPORT=stdio`, `OWUI_URL`, `ENABLE_CREATE_KNOWLEDGE=true` and `KNOWLEDGE_COLLECTION_NAME` in the MCPO entry.
4. Under the service account, create the matching knowledge collection and grant the intended group access. Configure a separate entry and collection per group. Restrict access to each tool accordingly.
5. Restart MCPO and verify downloads as a member of the intended group.

See [operating limits](safe-operation.md) before deploying to a shared environment.
