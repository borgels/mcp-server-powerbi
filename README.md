# mcp-server-powerbi

A [Model Context Protocol](https://modelcontextprotocol.io) server for [Microsoft Power BI](https://learn.microsoft.com/en-us/rest/api/power-bi/). It lets an MCP client (Claude or any other MCP-capable assistant) find reports and semantic models, ask the numbers behind them with DAX, follow refreshes and, when enabled, change semantic models (measures, calculated columns, relationships, hierarchies, translations, calculation groups), refresh them in whole or in part and change their refresh schedule.

> This is an independent, unofficial project. It is not developed, endorsed or supported by Microsoft. Power BI is a trademark of Microsoft.

- Acts as one person: it uses that person's Microsoft Entra access token (delegated), so their own rights in Power BI and the models' row-level security apply.
- Read-only by default; writes (model changes, refreshes, the refresh schedule) are opt-in per instance.
- Model changes are checked by Power BI before they are written (every new or changed DAX expression is run as a query), are written in one request so a batch is carried out together or not at all, and never touch security roles, data sources, queries, partitions or model settings.
- One access token per server instance; the server does no per-user authorization itself (see [Security model](#security-model)).
- Two transports: stdio for local clients, stateless streamable HTTP for containers and gateways.
- Embeddable: the `./gateway` export exposes the same tools, validation, policy and audit to a host application.

## Tools

| Tool | Purpose |
|---|---|
| `powerbi_list_workspaces` | Workspaces the person can see, optionally by name. |
| `powerbi_list_reports` | Reports in a workspace or in "My workspace", with the semantic model each one reads. |
| `powerbi_report_pages` | The pages of a report, in order. |
| `powerbi_list_datasets` | Semantic models (datasets) in a workspace: owner, refreshable, row-level security. |
| `powerbi_get_dataset` | One semantic model. |
| `powerbi_find` | Find reports and models by name across the person's workspaces (at most 200 searched; the answer says whether all were). |
| `powerbi_model_columns` | Tables, columns, measures (format string, folder, description; their DAX only for people with write permission on the model, as Power BI decides) and relationships of a model, with permission to query it only (`COLUMNSTATISTICS()` and the `INFO.VIEW` functions; `measuresListed` and `relationshipsListed` are false when Power BI does not list them for the person). |
| `powerbi_summarize` | Measures grouped by columns, filtered by values or a date range, optionally the top N. Built from names, never from DAX text. |
| `powerbi_chart_data` | Measures shaped for a chart or a map: typed fields, countries with ISO codes, time series with every period, hierarchy subtotals, top N plus "Other", previous period or year, measure against measure. |
| `powerbi_query` *(broad)* | One DAX query (`EVALUATE ...`) through Execute Queries. |
| `powerbi_refresh_history` | The latest refreshes of a model and why one failed. |
| `powerbi_refresh_schedule` | When a model refreshes automatically. |
| `powerbi_refresh_dataset` *(write)* | Start a refresh of a model now, without a mail from Power BI: the whole model, or single tables or partitions (enhanced refresh, Premium/PPU/Fabric capacity). |
| `powerbi_update_refresh_schedule` *(write)* | Change when a model refreshes automatically: on or off, days, times, time zone, mail on failure. |
| `powerbi_model_definition` | How a model is built: tables, columns (data and calculated, with DAX), measures with DAX, format strings, folders, descriptions, hierarchies, calculation groups, relationships, translation languages. Security roles are only counted; data sources and queries are not shown. |
| `powerbi_change_model` *(write, batch)* | Up to 50 changes to one model, together or not at all: measures, calculated columns, column and table properties, relationships, hierarchies, translations, calculation groups. |

Every tool answers in a fixed form (`outputSchema`). A DAX answer is `{ columns, rows, rowCount, truncated }`: the column names as Power BI gives them (`Table[Column]`, `[Measure]`) and one array of values per row.

### Chart-ready data

`powerbi_chart_data` gives an AI app what it needs to draw a chart or a map itself, rather than a picture of one. The answer is `{ fields, rows, ... }`, where each field has a `role` (`time`, `dimension`, `level`, `measure`, `comparison`, `change`, `change_ratio`, `versus_difference`, `versus_ratio`, `geo_code`), a `dataType`, its `source` in the model, a `geo` kind and a `unit`.

- **Maps:** a dimension whose name or values show it holds countries gets two extra fields with the ISO 3166-1 two- and three-letter codes, the keys most map libraries use. Codes are given only on an exact match of a code or a country name (in English, the Nordic languages, German, Dutch, French, Spanish, Italian, Portuguese, Polish, Czech and the Baltic languages); anything else is `null`. Region, municipality, city, postal code, latitude and longitude columns are marked in `geo`.
- **Time series:** `time: { column, from, to, grain }` with `day`, `week` (from Monday), `month`, `quarter` or `year` returns one row per member and period, at most 400 periods; a period without a value is `null`, not left out (`time.gapsFilled`). When every member in every period would be more than 10,000 rows, empty periods are left out instead.
- **Incomplete answers:** when Power BI returns more rows than are read (10,000), `incomplete` is true and nothing is filled in, since a missing row is then not a sign of no value.
- **Hierarchies:** `hierarchy: true` with the levels in `groupBy`, outermost first, adds subtotals and a grand total (`ROLLUPADDISSUBTOTAL`) and a `Level` field.
- **Top N:** `topN` on one dimension, plus one row `Other` for every other member.
- **Comparisons:** `compare: previous_period | previous_year` (needs `time`) adds the measure for the comparison range, the change and the change ratio. The previous period has the same number of periods (or days) just before and ends on the last day of a month or quarter (April compares with 1-31 March); a year earlier keeps each date, and 29 February compares with 28 February. `versus: "<measure>"` compares the other measures with that one per row (actual against budget).
- `suggestedViews` lists views that fit the data, as a hint.

Power BI computes every value, subtotals, the rest after a top N and the comparison included, so measures that do not add up (averages, distinct counts, ratios) stay correct. The queries are built from names as in `powerbi_summarize`, run as the signed-in person (row-level security applies) and are listed in `dax`. Execute Queries does not return the model's format strings, so a unit is only given when the caller passes it in `units`.

### Changing a semantic model

`powerbi_change_model` reads the model's definition through the Fabric REST API ([Get Semantic Model Definition](https://learn.microsoft.com/en-us/rest/api/fabric/semanticmodel/items/get-semantic-model-definition), TMSL form), makes the changes in memory and writes the whole definition back in one request ([Update Semantic Model Definition](https://learn.microsoft.com/en-us/rest/api/fabric/semanticmodel/items/update-semantic-model-definition)). Long-running operations are polled until they end (at most 120 seconds by default); a write that has not ended by then is reported as `unknown`. Before anything is written:

- every change is checked against the model: the object exists, a new name is free, a delete or rename leaves nothing broken. A measure or column used by a row-level security filter, column-level security, a calculated table, a KPI or a perspective is not renamed or deleted, because those are never changed here. A column named without its table outside its own table's calculated columns is not renamed. In a model with row-level security, a relationship is never removed, deactivated or narrowed to one direction, since the roles filter through it;
- security roles are not widened indirectly. The expression of a measure, calculated column or calculation item a row filter depends on, directly or through others, is never changed. A calculated column is computed at refresh without row-level security, so in a model with security roles a new or changed calculated column may read a table a row filter reaches (the filtered tables and those their filter flows to through relationships) or a column that column-level security hides only when it stays in its own row: columns of its own table, `RELATED` to a table its rows belong to, and row functions such as `IF`, `DIVIDE` or `FORMAT`; no measures, calculation groups, whole tables or other tables. A column hidden by column-level security is never copied. A change to a measure, calculated column, calculation item or relationship that would make a calculated column or calculated table already in the model read such data is refused too. Anything else is refused rather than guessed at;
- every new or changed measure and calculated column is run as a DAX query (`DEFINE MEASURE` / `DEFINE COLUMN`), so Power BI itself checks the expression (it binds every name and checks the syntax; the measures are not computed). A row that uses a name renamed in the same call must go in a call of its own. A row that is not accepted stops the whole call, and the answer names the row and the kind of DAX error (`syntax`, `unknown name`, `timeout` or `other`, never Power BI's own text, which names objects of the model). Only the host can turn the check off (`POWERBI_SKIP_DAX_CHECK`, or `skipDaxCheck` in the instance policy), for people who cannot run DAX queries; the caller of the tool cannot;
- the parts the server never changes are compared before and after: security roles and their members, data sources, Power Query expressions and parameters, partitions and their queries, the data columns, perspectives and every model property except `discourageImplicitMeasures` (which calculation groups require). Any difference stops the write.
- the definition is read again just before the write and compared with the one the changes were made to. If anyone changed the model in between (its security roles above all), nothing is written: read the model again and send the changes again. Fabric offers no version check on the write itself, so this narrows the window to the moment between that read and the write.

Renaming a measure or column updates references in the model's own DAX, relationships, hierarchies, sorting and translations. Reports in the Power BI service refer to fields by name, so a visual that uses a renamed field must be updated in the report. New calculated columns and calculation groups get their values at the next refresh. Data is never purged (`allowPurgeData` is never set), no table or data column is ever deleted, and `.platform` is never sent.

Each row's result names the object and, for a row that changed or deleted something, `before`: the values it had just before that row (`null` when it had none): for an update the fields the row gives, for a delete the whole object. It comes only with rows that were written (`ok`); after `unknown`, read the model. It holds text from the model (DAX, descriptions, captions), so the answer is marked as content from Power BI. The caller can say what changed and undo it by hand. The rows' `action`, `table`, `name` and `group` are the fields a host may log per row (`itemLogFields`). The answer has one outcome per row, as every batch tool does: all `ok`, all `failed` (Power BI refused the write; nothing changed) or all `unknown` (no answer; read the model before trying again).

### What Power BI requires

- **Delegated permissions** on the Power BI Service for the app that signs the person in (`Workspace.Read.All`, `Report.Read.All`, `Dataset.Read.All`, `Dataset.ReadWrite.All` for refreshes and the refresh schedule, and `SemanticModel.ReadWrite.All` for `powerbi_model_definition` and `powerbi_change_model`). The same access token is used for the Fabric REST API (`api.fabric.microsoft.com`), as Microsoft documents for its own hosted Power BI endpoints on that host. A service principal is not supported by this server: Execute Queries does not support one against a model with row-level security, and a person's own rights are what should apply.
- **DAX queries** (`powerbi_query`, `powerbi_summarize`, `powerbi_chart_data`, `powerbi_model_columns`) need Read **and Build** permission on the model and the tenant setting *Dataset Execute Queries REST API* (on by default). One query per call, at most 100,000 rows, 1,000,000 values or 15 MB, 120 queries per minute per person ([Microsoft](https://learn.microsoft.com/en-us/rest/api/power-bi/datasets/execute-queries)).
- **Licence:** Power BI Pro or Premium Per User, unless the content is on a Premium or Fabric capacity (F64 or larger).
- **Refreshes:** 8 on-demand refreshes per model per day on Pro, 48 on Premium or Fabric capacity. Refreshing single tables or partitions (enhanced refresh) needs a Premium, Premium Per User or Fabric capacity.
- **Model definitions:** Power BI gives and takes a model's definition only from a person with Write permission on the model (Contributor, Member or Admin in the workspace, or Write on the model). A model protected by an encrypted sensitivity label needs the right to remove the label. Push datasets and live connections have no definition to change. Microsoft documents no capacity requirement for the definition API; when Power BI refuses it for a workspace, the tool says so.

## Quick start

Requires Node.js 22 or later and a Microsoft Entra access token for the Power BI REST API (for a quick test: `az account get-access-token --resource https://analysis.windows.net/powerbi/api`). It expires after about an hour.

The package is not published to npm yet. Build it from source:

```bash
git clone https://github.com/borgels/mcp-server-powerbi.git
cd mcp-server-powerbi
npm ci
npm run build
```

Claude Code:

```bash
claude mcp add powerbi \
  --env POWERBI_ACCESS_TOKEN=<token> \
  -- node /path/to/mcp-server-powerbi/dist/transports/stdio.js
```

Claude Desktop (`claude_desktop_config.json`), or any client that launches stdio servers:

```json
{
  "mcpServers": {
    "powerbi": {
      "command": "node",
      "args": ["/path/to/mcp-server-powerbi/dist/transports/stdio.js"],
      "env": {
        "POWERBI_ACCESS_TOKEN": "<token>"
      }
    }
  }
}
```

### Docker and HTTP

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

## Configuration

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

## Embedding (`./gateway`)

A host application can run the tools in-process instead of over MCP. Until the package is on npm, a host depends on a tarball made with `npm pack` from a tagged commit, or on the git repository:

```ts
import { createPowerbiGateway, powerbiToolCatalog } from 'mcp-server-powerbi/gateway';

// One instance per person and call, with that person's current access token (the host renews it).
const gateway = createPowerbiGateway({ accessToken: token, policy: { enableWrites: false, audit } });
const result = await gateway.callTool('summarize', {
  datasetId: '66666666-7777-4888-9999-000000000000',
  measures: ['Sales Amount'],
  groupBy: [{ table: 'Date', column: 'Month' }],
  filters: [{ column: { table: 'Date', column: 'Date' }, from: '2026-01-01', to: '2026-12-31' }],
}, { caller: 'person-1' });
```

- **Explicit credentials.** `accessToken` is required; a missing value throws when the gateway is created. `baseUrl` is optional and defaults to `https://api.powerbi.com/v1.0/myorg`. A gateway never reads `POWERBI_ACCESS_TOKEN` or `POWERBI_BASE_URL` from the environment, so one person cannot silently fall back to the process's credentials. The stdio and HTTP transports still read them from the environment. The server never sees a refresh token: the host signs the person in, keeps and renews the token, and creates an instance with the current one.
- **Several people in one process.** Create one gateway per access token. Each instance redacts error text, tool results and audit records with its own key only; no secret is kept in a process-wide registry, and a dropped instance releases its key.
- **Instance policy from the host.** Pass `policy` to `createPowerbiGateway`: `enableWrites` (default false), `skipDaxCheck` (default false; see `powerbi_change_model`), `disabledTools` (must name known tools) and `audit`, a function that receives each audit record instead of `POWERBI_AUDIT_LOG` (without it the instance writes no audit; a write tool does not run if the sink throws on its start record). An instance with `policy` reads none of `POWERBI_ENABLE_WRITES`, `POWERBI_SKIP_DAX_CHECK`, `POWERBI_DISABLED_TOOLS`, `POWERBI_AUDIT_LOG` or `POWERBI_ALLOW_CUSTOM_BASE_URL`, so tenants in one process can have different settings. Without `policy` the instance uses the environment, like the MCP server. Each call runs in a scope of its own, so a call made from inside another instance's call never inherits its policy, sink or redactor, and every audit record is redacted as a whole with the instance's own key before the sink sees it. The limits (`POWERBI_TIMEOUT_MS`, ...) are still read from the environment and apply to every gateway in the process. Per-user and per-tenant authorization is the host's job.
- **Result format.** A successful `callTool` result has `structuredContent` and one text block: a short summary, a blank line, and the same data as compact JSON, as the MCP specification recommends (many clients read only the text). The JSON is built from the redacted result, so it holds exactly `structuredContent`. An error result has only its text (a batch in which every row failed also keeps its outcome per row in `structuredContent`), and, when the upstream API answered with an HTTP error, `failure: { httpStatus, requestId? }`: the status, and the vendor's request id from a response header (`REQUEST_ID_HEADERS` in `src/errors.ts`) only when it is a hex id of 8 to 64 characters (one run of hex digits, or groups of four or more joined by single hyphens, as in a UUID) and does not hold the shape of a personal number. A host can count failures from it without reading their text. Never the response body, the vendor's error code or message.
- **Answers in a fixed form.** A tool that declares an output form (`outputSchema` in the catalog and on `gateway.tools`, JSON Schema with an object root) returns its data as `structuredContent` in exactly that form: amounts as decimal strings with exactly two decimals and an ISO 4217 currency code (or integers in minor units, named so, also for a currency with 0 or 3 decimals), dates as ISO 8601, a value the vendor did not give as `null`. A host can list the form to its clients and check each answer against it. Over MCP the server checks the answer itself before it sends `structuredContent`; one that does not fit is never refused, it goes on as text only behind a note that the call succeeded, marked as an error for the protocol only (a client with the form refuses a successful answer without `structuredContent`). A tool without a form passes the vendor's data on as before.
- **Act as a person.** A host that has verified the person a call is made for passes `actAs: { email, name? }` in the call context (`src/act-as.ts`). A handler reads it with `currentActAs()` and makes the call's changes as the person's own user in the system, found by that email (a header or a user field, as the vendor documents it). When the person has no single active user there, or the key may not act for others, the handler throws `ActAsRefusedError` and the result is an error with `actAsRefused` (`no_user`, `not_permitted`) and a fixed text: a change is never made as the key's own user instead. A malformed `actAs` refuses the call (`invalid`) before anything is sent. Whether a read also goes as the person is decided per server and written in its README. The server adds the email to no audit record, text or field of its own; data the system returns is passed on as it is. Only an absent `actAs` means no person (`null` is refused). Without `actAs` every call runs as the key's own user. This server does not use `actAs`: the access token is already the person's own, so every call is made as that person in Power BI.
- **Changes in batch.** `powerbi_change_model` is a batch tool: up to 50 changes to one model in one call, written together in one request, so every row has the same outcome (all `ok`, all `failed` or all `unknown`). The rest of this paragraph describes the shared batch code, as used by batch tools in general. A batch tool changes many independent rows in one call (`src/batch.ts`): its input is `items`, 1 to 200 rows (`MAX_BATCH_ITEMS`; a tool may set a lower limit for its API, never a higher one). Every row is checked before anything is sent (its schema, then the tool's own check, such as two rows for the same record); one bad row and nothing is sent, and the error names the row (`items[3].price`). Where the API has a batch endpoint the rows go through it, split into the vendor's own chunk size; otherwise each row is its own request, at most 4 at a time (`BATCH_CONCURRENCY`). After a 401, 403 or 429 the rows not yet sent are not sent. The answer's `structuredContent` has `total`, `ok`, `failed`, `unknown` and `items`, one outcome per row by its `index`: `ok`, `failed` (certainly not carried out, with the reason: never sent, or its write request itself was refused with a 4xx other than 408) or `unknown` (a timeout, a 3xx, a 408 or a 5xx on the write, or any error from a request after the write: it may have been carried out, so check it before repeating it). A server marks the one request that writes a row with `rowWrite`; an error from any other request leaves the row `unknown`. The person to act as is resolved once, before the rows are sent. A result withheld by the key check says that the rows may have been carried out. The text says first what happened to the rows; it says that the call changed nothing only when every row failed, and only then is the result an error. The catalog marks a batch tool with `batch: { itemsField: 'items', maxItems, itemLogFields }`: `itemLogFields` names the fields of a row a host may log (ids, numbers, amounts; never free text), so a host can write one log line per row before it calls the tool and one outcome per row after it. For the host's permission check a batch is one call to one tool.
- **Tool catalog.** `powerbiToolCatalog` is a frozen list of every tool: `name` (without the `powerbi_` prefix), `title`, `description`, `riskLevel` (`read`, `write` or `destructive`), `enabledByDefault`, `inputSchema` (JSON Schema), `outputSchema` (JSON Schema, only on a tool with a fixed answer form), `batch` (only on a batch tool, see above), `broad` (true when a tool can read more than its name says, so a host gives it only to roles that may read everything) and `upstream`, the API requests the tool may make (`access`, `method` and path template). It is generated from the same tool table as the MCP server, so it cannot drift from the registered tools. `powerbiGatewayTools` holds the same definitions without `upstream` and `broad`; `gateway.tools` lists those enabled on the instance.

## Threat model

What this server guarantees about the access token ("the key" below), and what it does not. It is
the yardstick for every change that touches errors, results or audit.

**Scope.** Guarantees (a), (b) and (c) apply to the embeddable gateway
(`./gateway`), the surface a multi-tenant host uses. The standalone MCP
server, configured from the environment for one key, keeps best-effort
redaction: its errors and audit records are redacted with its key, but it is
not held to these guarantees.

**Guaranteed:**

- **(a) The key never reaches anything persisted or shared:** audit sinks and
  the audit log file, logs, error texts, export hooks or files. Errors are
  our own texts; audit records and everything a gateway instance returns are
  redacted with the instance's own key before they leave it.
- **(b) No vendor-controlled free text in errors.** An error carries our own
  fixed text, the HTTP status, numbers we parse (Retry-After), and codes from
  a fixed list we wrote down; never a response body, a vendor message or
  code, a redirect's `Location`, a type or field name from the vendor, or
  the message of an error thrown while reading a response. A failure kept
  inside an otherwise returned result is the status or a fixed text as well.
  Errors never quote the key, the configured address or a refused configuration value (a timeout names its limit in milliseconds).
- **(c) Results go only to the tenant whose key it is.** One gateway
  instance per tenant; every call runs in a scope of its own; nothing about a
  tenant is kept in process-wide state. The MCP server serves one key.

**Not guaranteed (residual risk):** a vendor that deliberately echoes the
customer's own key back in data. Results are redacted on a best-effort
basis: the exact key, its URL- and JSON-encoded forms and any piece of it of
6 characters or more, in strings, object keys and the string form of
numbers and booleans, are replaced by `"‹redacted›"` before anything is
serialised. A key that comes back otherwise transformed (split into pieces
shorter than 6 characters, reversed, re-encoded, hashed) is not recognised.
Such data reaches only the tenant whose key it is, which already holds the
key. **What leaves a gateway holds no piece of the key.** This is checked at
the sink, not inferred from our texts: every output is checked in its final
form, and one that holds a piece of 6 characters of the key (or of one of
its encoded forms) is replaced by a fixed fallback. The outputs are the tool
list, every tool result as a whole (outer fields such as `isError`
included), audit records and stderr lines, and construction errors. A result becomes a fixed
"withheld" error, an audit record or line becomes a fixed one, and a
construction error becomes the fixed refusal. Every error a gateway throws is a fresh error in final form: no `cause`, a `stack` of only `name: message` (no frames, paths or function names), and name, message and stack masked against the secret. The fallbacks are a small,
closed set (`src/fallbacks.ts`), and a key that shares a piece with any of
them, or with the tool list, is refused when the gateway is created.

**Key admission.** Every key is a secret the vendor issues. A gateway
accepts only printable ASCII (0x21-0x7E) of at least 16 characters, checked
before anything is built from the key. As a cheap first filter it also
refuses a key that shares a piece of 6 characters with a string literal in
`src/` (`src/fixed-corpus.generated.ts`, kept up to date by a test). The
refusal is a fixed text that never repeats the key. The standalone MCP server applies the same redaction to errors
and audit records on a best-effort basis; its successful results are passed
on as the API returned them.

## Security model

- **One person per instance.** Every call acts with the rights of the configured access token: one person's own rights in Power BI, with row-level security applied to them. Give the app that gets the token only the delegated permissions above.
- **Per-user authorization belongs in front of the server.** The server checks a single bearer token and does not know the end user. For multi-user use, run it behind an identity-aware gateway that decides which users may call which tools, holds the bearer token, and is the only network path to the server. Hosts can also embed the tools through the `./gateway` module export and pass the caller identity into the audit log.
- **Tool access is not data access.** A gateway controls who may call which tool; what the person can see is decided by Power BI. `powerbi_query` is marked `broad`: it can read anything in a model the person may query.
- **Writes are off by default.** `powerbi_refresh_dataset` starts a refresh; it deletes nothing and is annotated as not destructive. `powerbi_change_model` and `powerbi_update_refresh_schedule` are annotated destructive (a change can delete a measure or overwrite a schedule). Nothing in this server changes security roles, members, sharing, data sources, credentials, gateways or workspace settings, and nothing deletes a model, a report or a workspace. Read-only tools get a client that refuses every POST except a DAX query to an `executeQueries` path and reading a model definition (`getDefinition`). When `POWERBI_AUDIT_LOG` is set, a write tool does not run unless its start record is written; without it there is no audit record.
- **No answers are kept.** What the API answers is passed on to the caller and never stored or cached, not even briefly in memory: every call asks the API again. Rate limits are handled by retrying within a budget, not by reusing an earlier answer. The conformance test (`test/conformance.test.ts`) flags a cache in `src/`.
- **Vendor error text is not quoted.** From a Fabric error answer only its `errorCode` is read, and only when it is one of a fixed list the server explains in its own words.
- **DAX errors are not quoted.** When Power BI refuses a query, the answer says so in our own words (and by status), never with Power BI's message, which can quote data. `powerbi_summarize` builds its query from names: every table, column and measure name and every value is quoted, so input cannot add DAX of its own.
- **Upstream content is untrusted input.** Data returned by the API may be written by anyone with access to it. Tool results label it as data; clients that combine this server with other tools should treat it accordingly.
- **The access token stays on the API origin.** Redirects are never followed, the base URL must be `https` on `api.powerbi.com`, and error messages and audit records are redacted (by each instance, with that instance's key) and size-capped. See the threat model above for what is and is not guaranteed.
- **The HTTP transport fails closed.** It refuses to start on a non-loopback address or with any origin allowed unless a token is set, compares tokens in constant time, throttles failed authentication per client address, checks `Origin` and `Host` (DNS rebinding), and caps request bodies.

Report vulnerabilities as described in [SECURITY.md](SECURITY.md).

## Development

```bash
npm run dev          # stdio transport
npm run dev:http     # HTTP transport on 127.0.0.1:3000
npm run typecheck
npm test
npm run build
```

`test/conformance.test.ts` checks the baseline shared by all servers built from this template: license, Node versions, strict type checking, CI steps and pinned actions, Dependabot, README sections, changelog, no answer cache, and a title, risk level and input schema for every tool in the catalog. It is the same file in every server; change it in the template, never in a server.

Project layout:

| Path | Contents |
|---|---|
| `src/tools/powerbi.ts` | Shared tool table (MCP and gateway), policy and audit wrapper. |
| `src/powerbi/` | Upstream client, API calls, policy, audit, tool annotations. |
| `src/transports/` | stdio and HTTP entry points; HTTP auth, origin and host checks. |
| `src/gateway.ts` | Embeddable entry point (`./gateway` export). |
| `src/config-env.ts` | Validated environment readers. |

## Releasing

1. Bump the version in `package.json`, `server.json` (`version` and the npm package `version`) and `src/version.ts`; tests and CI check that they agree. Update `CHANGELOG.md`. Merge.
2. Tag the merged commit and push the tag: `git tag vX.Y.Z && git push origin vX.Y.Z`. Every version gets its tag, also one that is only used embedded, so each published or vendored package can be traced to its commit.
3. `release.yml` tests, packs and publishes the tarball to npm through trusted publishing (no stored token; npm adds provenance when the repository is public), then publishes `server.json` to the MCP Registry. Versions already on npm or in the registry are skipped, so a failed run can be re-run. Pre-release tags (`vX.Y.Z-rc.1`) go to the npm dist-tag `next` and not to the registry. `publish.yml` pushes the `vX.Y.Z` image.

The first version of a new package is published by hand; see the header of `.github/workflows/release.yml` (and [docs/NEW-SERVER.md](docs/NEW-SERVER.md)).

## License

The code is source-available under the [Functional Source License, Version 1.1, ALv2 Future License](LICENSE) (FSL-1.1-ALv2).

In plain words:

- **Allowed:** reading the code, running it, changing it, using it inside your own organisation (also commercially), using it for non-commercial education and research, and contributing changes back.
- **Not allowed:** making it, or something built from it, available to others as a commercial product or service that competes with it, for example a hosted service with the same functionality.
- **Becomes Apache-2.0:** each version is also licensed under the Apache License 2.0 from two years after it is released.

The terms in [LICENSE](LICENSE) are what apply; this summary does not replace them.
