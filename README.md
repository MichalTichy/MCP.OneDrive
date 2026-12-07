# OneDrive MCP

A small MCP server that lets AI agents (Samwise through Codex Gateway) read and write files in **one chosen folder
of a personal OneDrive**, including all its subfolders, and nothing else.

- **One root folder.** An administrator picks it in the web UI. It is stored by drive and item ID, so renaming or
  moving the folder in OneDrive does not break access. No MCP tool can change it.
- **Read and write, no delete.** Browse, search, download, upload/overwrite, create folders, rename/move within the root.
- **Web UI** at `/`: connect the Microsoft account (device-code sign-in), choose the root folder with a folder picker,
  and preview what agents can see.
- .NET 10, ASP.NET Core minimal API, official [`ModelContextProtocol.AspNetCore`](https://www.nuget.org/packages/ModelContextProtocol.AspNetCore)
  SDK, Streamable HTTP transport (stateless) at `/mcp`, Microsoft Graph via MSAL.

## Security model: who enforces the root folder

Microsoft Graph cannot restrict a delegated token for a **personal** account to an arbitrary existing folder
(`Files.SelectedOperations.Selected` is for work/school accounts, `Files.ReadWrite.AppFolder` only covers
`Apps/<app name>`). The token therefore has `Files.ReadWrite` on the whole OneDrive, and **this server enforces the
root folder**:

- Tools accept only paths relative to the root (`Projects/plan.md`). `.`/`..`, empty segments, backslashes and the
  characters `" * : < > ? |` are rejected before Graph is called. Item IDs are never accepted from agents.
- Paths are resolved by Graph relative to the root's item ID (`/drives/{drive}/items/{root}:/a/b`), so they cannot
  leave the root.
- Resolved items must be on the root's drive and must not be shortcuts (`remoteItem`) to other content; shortcuts
  are also hidden from listings.
- Search is scoped to the root, and every hit is additionally verified by walking its parent chain up to the root.
  Anything that does not reach the root is dropped.
- Moves accept only a destination path inside the root and refuse moving a folder into itself.
- The token cache (refresh token) stays in this server's data volume. Gateway holds only the MCP API key; agents get
  neither.

The MCP API key opens only `/mcp`; the admin password opens only the web UI. They must be different.

## MCP tools

All `path` arguments are relative to the root folder; an empty path means the root itself.

| Tool | Kind | What it does |
| --- | --- | --- |
| `onedrive_list_folder(path?)` | read | Files and subfolders of a folder (folders first, up to 1000 items). |
| `onedrive_search(query, path?, limit?)` | read | Name/content search in the root or a subfolder; returns relative paths. |
| `onedrive_get_item(path)` | read | Metadata: type, size, MIME type, last modified, web URL. |
| `onedrive_read_file(path)` | read | The file as an MCP embedded binary resource. |
| `onedrive_write_file(path, agentFileUrl? \| textContent? \| base64Content?, overwrite?)` | write | Create a file (missing folders are created); replace only with `overwrite: true`. |
| `onedrive_create_folder(path)` | write | Create a folder and missing parents; idempotent. |
| `onedrive_move_item(path, destinationPath)` | write | Rename and/or move within the root; fails if the destination exists. |

There is deliberately **no delete tool**. An overwritten file keeps its previous version in OneDrive's version history.

**Files and Codex Gateway.** `onedrive_read_file` returns an embedded resource with the URI
`artifact://onedrive/<path>`. Gateway materializes it into the agent's run workspace and returns the local path and
an `agentFileUrl`, which can be passed on, e.g. as an e-mail attachment. For uploads, the agent passes the
`./artifacts/<file>` path of a generated file as `agentFileUrl`; Gateway replaces it with a short-lived
`http://gateway:8080/_internal/mcp/artifacts/<token>` URL that this server downloads. Only URLs of exactly that shape on
`ONEDRIVE_GATEWAY_URL` are accepted (no redirects), and Gateway's `X-Content-SHA256` header is verified. This is the
same convention as File Storage MCP, the mail server and Teams MCP. `textContent` is handy for Markdown/CSV notes;
`base64Content` for small binaries. The file size limit (default 25 MB) applies in both directions.

## Microsoft Entra app registration (once)

1. [Entra admin center](https://entra.microsoft.com/) → **App registrations** → **New registration**.
   - Supported account types: **Personal Microsoft accounts only** (or "any organizational directory and personal
     Microsoft accounts").
   - No redirect URI is needed.
2. **Authentication** → **Allow public client flows: Yes** (required for device-code sign-in).
3. **API permissions** → Microsoft Graph → **Delegated**: `Files.ReadWrite`, `User.Read` (`offline_access` is
   requested automatically). Personal accounts consent during sign-in.
4. Copy the **Application (client) ID** to `ONEDRIVE_CLIENT_ID`. No client secret is used.

## Configuration

| Variable | Default | Meaning |
| --- | --- | --- |
| `ONEDRIVE_MCP_API_KEY` | *(required)* | Key for `/mcp`, sent by Gateway as `X-Api-Key`. |
| `ONEDRIVE_ADMIN_PASSWORD` | *(required)* | Web UI password (HTTP Basic, any user name). Must differ from the API key. |
| `ONEDRIVE_CLIENT_ID` | *(empty)* | Entra application (client) ID. Without it the server runs, but sign-in is disabled and the UI and tools report it as missing. |
| `ONEDRIVE_TENANT` | `consumers` | Authority tenant; `consumers` for personal Microsoft accounts. |
| `ONEDRIVE_DATA_DIR` | `/data` | Token cache (`token-cache.bin`) and chosen root (`root.json`). Treat as a secret. |
| `ONEDRIVE_MAX_FILE_MB` | `25` | Maximum file size for reads and writes (matches Gateway's per-file transfer limit). |
| `ONEDRIVE_GATEWAY_URL` | *(empty)* | Origin of Codex Gateway's `McpGateway:RunnerBaseUrl`, in Compose `http://gateway:8080`. Required for `agentFileUrl`. |
| `ONEDRIVE_GRAPH_URL` | `https://graph.microsoft.com/v1.0` | Graph endpoint (tests point it at a fake). |

Endpoints: `/mcp` (MCP, API key), `/` and `/browse` (UI, admin password), `/health` (anonymous).

## Running with Docker Compose

```powershell
Copy-Item .env.example .env   # then fill in the values; generate secrets e.g. with:
[Convert]::ToHexString([Security.Cryptography.RandomNumberGenerator]::GetBytes(32))
docker compose up -d --build
```

`compose.yaml` joins Codex Gateway's private backend network (`codex-gateway-backend`, override with
`GATEWAY_NETWORK`), so Gateway reaches the server as `http://onedrive-mcp:8080/mcp`. The container also needs normal
outbound internet access to `login.microsoftonline.com` and `graph.microsoft.com`. The UI is published on host port
`8091` (`ONEDRIVE_UI_PORT`); bind it to a LAN address (`ONEDRIVE_UI_BIND_ADDRESS`) or put it behind an HTTPS reverse
proxy, because Basic auth sends the password with every request.

The Gateway network must exist (start Samwise/Gateway first), or create it once with
`docker network create codex-gateway-backend`.

## First setup in the web UI

1. Open `http://<host>:8091/`, sign in with any user name and `ONEDRIVE_ADMIN_PASSWORD`.
2. **Connect Microsoft account** → open the shown Microsoft URL, enter the code, sign in with the personal account and
   accept the permissions. The page refreshes itself until the account shows as connected.
3. **Choose folder…** → browse to the folder agents should use → **Use this folder as root**.
4. The home page now shows the root's full path and the first-level content agents can see.

Use **Renew sign-in** if Microsoft ever expires the refresh token (the tools then report that the sign-in must be
renewed). **Clear** removes the root, after which every tool call is refused.

## Registering in Codex Gateway

1. Give the **Gateway container** the key in an environment variable, e.g. `ONEDRIVE_MCP_API_KEY` (same value as this
   server's). The secret stays in Gateway; it never reaches the runner.
2. In the Gateway admin UI add an MCP server:
   - ID e.g. `onedrive`, transport **HTTP**, URL `http://onedrive-mcp:8080/mcp`,
   - execution mode **Gateway** (needed for file materialization and `agentFileUrl` rewriting),
   - header mapping `X-Api-Key=ONEDRIVE_MCP_API_KEY`.
3. Discover the tools; you should see the seven `onedrive_*` tools.
4. Grant tools to the Samwise API keys:
   - **Planning** (and intake, if needed): `onedrive_list_folder`, `onedrive_search`, `onedrive_get_item`,
     `onedrive_read_file`,
   - **Execution**: the read tools plus `onedrive_write_file`, `onedrive_create_folder`, `onedrive_move_item`.

## Development

```powershell
dotnet test   # MCP tools over real HTTP against an in-memory fake Graph and fake Gateway; UI and auth
$env:ONEDRIVE_MCP_API_KEY="dev-key"; $env:ONEDRIVE_ADMIN_PASSWORD="dev-admin"; $env:ONEDRIVE_CLIENT_ID="<client id>"
$env:ONEDRIVE_DATA_DIR="./data"; dotnet run --project src/OneDriveMcp
```

Code in `src/OneDriveMcp`: `ScopedDrive.cs` (path rules and root confinement — the security boundary),
`DriveTools.cs` (MCP tools), `GraphClient.cs` (Graph HTTP), `TokenSource.cs` (MSAL device code + token cache),
`RootStore.cs` (chosen root), `AdminUi.cs` (web UI) and `App.cs` (configuration, auth, endpoints).
