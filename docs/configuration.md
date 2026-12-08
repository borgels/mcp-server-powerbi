# Configuration

Every setting the server reads, and how to run it in Docker. What Power BI requires (permissions, licences, limits) is in [tools.md](tools.md#what-power-bi-requires).

## Environment variables

Configuration is read from the environment (see `.env.example`). Invalid numbers, booleans, URLs and unknown tool names stop the server at startup. Booleans accept `true`/`false`, `1`/`0`, `yes`/`no` and `on`/`off`.

### Upstream API

| Variable | Default | Description |
|---|---|---|
| `POWERBI_ACCESS_TOKEN` | – | **Required.** A person's Microsoft Entra access token for the Power BI REST API (delegated). |
| `POWERBI_BASE_URL` | `https://api.powerbi.com/v1.0/myorg` | Base URL of the API. Must be on `api.powerbi.com` (loopback `http` is allowed for local mocks). |
| `POWERBI_FABRIC_BASE_URL` | `https://api.fabric.microsoft.com/v1` | Base URL of the Fabric REST API, used for model definitions. Must be on `api.fabric.microsoft.com`. |
| `POWERBI_ALLOW_CUSTOM_BASE_URL` | `false` | Allow a base URL outside `api.powerbi.com` and `api.fabric.microsoft.com`. |
| `POWERBI_TIMEOUT_MS` | `30000` | Timeout per request attempt. |
| `POWERBI_MAX_CONCURRENCY` | `4` | Maximum concurrent upstream requests. |
| `POWERBI_MAX_RESPONSE_BYTES` | `10485760` | Largest response body read (at most 100 MB). |

### Access control

| Variable | Default | Description |
|---|---|---|
| `POWERBI_ENABLE_WRITES` | `false` | Enable the write tools (`powerbi_change_model`, `powerbi_refresh_dataset`, `powerbi_update_refresh_schedule`). |
| `POWERBI_SKIP_DAX_CHECK` | `false` | Change models without first letting Power BI check new DAX with a query. Only for people who cannot run DAX queries (Build permission or the tenant setting missing). |
| `POWERBI_DISABLED_TOOLS` | – | Comma-separated tool names to disable, with or without the `powerbi_` prefix. |
| `POWERBI_AUDIT_LOG` | – | Path of a JSONL audit log: one record per tool call start, finish and error, with ids in clear text, free text hashed, duration, status and the caller passed by an embedding host. Write tools refuse to run if the log cannot be written. |

### HTTP transport

| Variable | Default | Description |
|---|---|---|
| `MCP_HTTP_TOKEN` | – | Bearer token, at least 32 printable ASCII characters (also on loopback). Required unless bound to loopback. |
| `MCP_HTTP_HOST` or `HOST` | `127.0.0.1` (`0.0.0.0` in the image) | Bind address; `MCP_HTTP_HOST` takes precedence. |
| `PORT` | `3000` | Listen port. |
| `MCP_ALLOWED_ORIGINS` | localhost origins | Comma-separated browser origins allowed to call the server. |
| `MCP_ALLOW_ANY_ORIGIN` | `false` | Allow any origin; requires a token. |
| `MCP_ALLOWED_HOSTS` | loopback names on a loopback bind | Comma-separated accepted `Host` header names. |
| `MCP_MAX_BODY_BYTES` | `10485760` | Maximum request body. |
| `MCP_AUTH_FAILURE_LIMIT`, `MCP_AUTH_FAILURE_WINDOW_MS` | `20`, `60000` | Failed-authentication limit per client address; `0` disables it. |
| `MCP_HTTP_ALLOW_UNAUTHENTICATED` | `false` | Permit a non-loopback bind without a token. Only for isolated networks. |

## Docker and HTTP

Images are published to `ghcr.io/borgels/mcp-server-powerbi`: `latest` and the commit SHA from `main`, and `vX.Y.Z` for release tags. The container serves streamable HTTP at `/mcp` on port 3000, plus an unauthenticated `GET /healthz`.

```bash
TOKEN=$(openssl rand -hex 32); echo "$TOKEN"
docker run -d --name powerbi-mcp -p 127.0.0.1:3000:3000 \
  -e POWERBI_ACCESS_TOKEN=<token> \
  -e MCP_HTTP_TOKEN="$TOKEN" \
  ghcr.io/borgels/mcp-server-powerbi:latest

claude mcp add --transport http powerbi http://127.0.0.1:3000/mcp \
  --header "Authorization: Bearer $TOKEN"
```

To keep an audit log in the container, mount a writable directory and point `POWERBI_AUDIT_LOG` into it (e.g. `-v powerbi-audit:/audit -e POWERBI_AUDIT_LOG=/audit/audit.jsonl`); the image runs as the `node` user and `/app` is not writable.

Clients send `Authorization: Bearer <MCP_HTTP_TOKEN>`. The server will not start on a non-loopback address without a token of at least 32 characters. It does not terminate TLS; run it behind a reverse proxy or gateway that does.
