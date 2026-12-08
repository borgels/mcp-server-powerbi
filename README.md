# mcp-server-powerbi

A [Model Context Protocol](https://modelcontextprotocol.io) server for [Microsoft Power BI](https://learn.microsoft.com/en-us/rest/api/power-bi/). It lets Claude, or any other MCP-capable assistant, find reports and semantic models, answer questions with the numbers behind them, give chart-ready data, follow refreshes and, when changes are turned on, change semantic models (measures, calculated columns, relationships and more), refresh them and change their refresh schedule.

> This is an independent, unofficial project. It is not developed, endorsed or supported by Microsoft. Power BI is a trademark of Microsoft.

- **Acts as one person.** It uses that person's own sign-in, so their rights in Power BI and the models' row-level security apply.
- **Read-only by default.** Changes run only when you turn them on.
- **Safe model changes.** Power BI checks every new DAX expression before anything is written, a batch is written together or not at all, and security roles, data sources, queries, partitions and model settings are never touched.
- **Built to be run for others.** The access token is kept out of errors, logs and the audit log, nothing is cached, and a host can embed the tools.

## What you can ask

The answers below are shortened. The company, models and numbers are made up.

**"What were sales per region last quarter, compared with the quarter before?"**
> North 4.2 m (up 8 %), South 3.1 m (down 2 %), West 2.7 m (up 11 %). Total 10.0 m, up 5 %.

Uses `powerbi_chart_data` with `compare: previous_period`.

**"Draw monthly revenue for this year as a line chart."**
> *A line chart drawn by the assistant from twelve monthly values, with empty months shown as gaps.*

Uses `powerbi_chart_data` with `time`.

**"Which report shows the customer churn numbers?"**
> *Customer Health* in the workspace Sales Analytics, reading the model *CRM Core*.

Uses `powerbi_find`.

**"Why did the Finance model not refresh last night?"**
> The 02:00 refresh failed after 14 minutes with a data source error. The last successful refresh was yesterday at 02:00.

Uses `powerbi_refresh_history`.

**"Add a measure Gross Margin % to the Sales model: gross margin divided by revenue, as a percentage."**
> The measure *Gross Margin %* is added to the table Sales with the format 0.0 %. Power BI accepted the expression before it was written.

Uses `powerbi_change_model`.

## What it covers

| Area | What the assistant can do |
|---|---|
| Finding things | Workspaces, reports and their pages, semantic models, search by name |
| Numbers | Measures by columns and filters, chart- and map-ready data, a DAX query |
| Models | How a model is built (read); measures, calculated columns, relationships, hierarchies, translations and calculation groups (change) |
| Refreshes | History and schedule (read); start a refresh, change the schedule |

## Tools

Every tool, chart-ready data, how a model change is checked and what Power BI requires: [docs/tools.md](docs/tools.md).

## Quick start

Requires Node.js 22 or later and a Microsoft Entra access token for the Power BI REST API (for a quick test: `az account get-access-token --resource https://analysis.windows.net/powerbi/api`). It expires after about an hour.

The package is not published to npm. From the next release on, each [GitHub release](https://github.com/borgels/mcp-server-powerbi/releases) has the package tarball attached (`npm install -g https://github.com/borgels/mcp-server-powerbi/releases/download/vX.Y.Z/mcp-server-powerbi-X.Y.Z.tgz` puts the `mcp-server-powerbi` command on your PATH). Until then, build it from source:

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

Add `POWERBI_ENABLE_WRITES=true` to allow changes. A Docker image that serves HTTP is described in [docs/configuration.md](docs/configuration.md#docker-and-http).

## Configuration

All settings, and Docker and HTTP: [docs/configuration.md](docs/configuration.md).

## Embedding (`./gateway`)

Running the tools inside your own application, with each person's own access token: [docs/embedding.md](docs/embedding.md).

## Security model

- Every call acts with the rights of one person in Power BI, with row-level security applied. Put per-user access control in a gateway in front of the server, or embed the tools.
- The access token is sent only to Power BI and Fabric, and is redacted from errors, logs and the audit log. Answers are never stored or cached.
- Power BI's own error texts are not quoted, and text from Power BI is treated as data, not as instructions.
- Reports and models can contain personal data, which reaches the language model your client uses.

The full security model is in [docs/security.md](docs/security.md#security-model). Report vulnerabilities as described in [SECURITY.md](SECURITY.md).

## Threat model

What is and is not guaranteed about the access token: [docs/security.md](docs/security.md#threat-model).

## Development

```bash
npm ci
npm run typecheck
npm test
```

Project layout and the conformance test: [docs/development.md](docs/development.md). See also [CHANGELOG.md](CHANGELOG.md) and [CONTRIBUTING.md](CONTRIBUTING.md).

## Releasing

How a version is tagged and released: [docs/development.md](docs/development.md#releasing).

## License

The code is source-available under the [Functional Source License, Version 1.1, ALv2 Future License](LICENSE) (FSL-1.1-ALv2).

In plain words:

- **Allowed:** reading the code, running it, changing it, using it inside your own organisation (also commercially), using it for non-commercial education and research, and contributing changes back.
- **Not allowed:** making it, or something built from it, available to others as a commercial product or service that competes with it, for example a hosted service with the same functionality.
- **Becomes Apache-2.0:** each version is also licensed under the Apache License 2.0 from two years after it is released.

The terms in [LICENSE](LICENSE) are what apply; this summary does not replace them.
