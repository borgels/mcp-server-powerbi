# Changelog

## Unreleased

- The package is not on npm: README and server.json no longer offer `npx`; install from the tarball on the GitHub
  release. `release.yml` attaches the tarball to a release for the tag and skips npm and the MCP Registry until the
  repository variable `NPM_PUBLISH` is `true`.

## 0.3.1

Safer model changes, measures for readers, and the values before each change.

- `powerbi_model_columns` lists measures (format string, folder, description, hidden; the DAX for people with write permission) and relationships too,
  through the `INFO.VIEW` functions over Execute Queries: someone who may only query a model now sees its measures,
  without permission to change it. `measuresListed` and `relationshipsListed` say when Power BI did not list them.
  The output form gains `tables[].measures`, `relationships`, `measuresListed` and `relationshipsListed`: a client
  that checks answers against the old form with strict objects needs the new one.
- `powerbi_change_model` answers with `before` per row: the values a change or delete replaced, so the caller can say
  what changed and undo it by hand. The answer is now marked as content from the model (`returnsUpstreamContent`).
  `itemLogFields` adds `table`, `name` and `group`.
- Documentation: the README builds from source (the package is not on npm yet) and describes `powerbi_change_model`
  as a batch tool; server.json and .env.example name every write tool; SECURITY.md describes the gateway.
- `powerbi_change_model` reads the model again just before writing and writes nothing when it changed since it was
  read, so a change made meanwhile (to the security roles above all) is not overwritten.
- `powerbi_change_model` no longer widens row-level security indirectly: it refuses to change the expression of a
  measure or calculated column a role's row filter depends on (also through other measures and columns), and a new or
  changed calculated column that reads a table a row filter reaches unless it stays in its own row (its own table's
  columns, RELATED and row functions), or a column column-level security hides. Changes to measures, calculation items
  or relationships under calculated columns and tables already in the model are checked the same way.
- DAX errors are classified: `powerbi_query`, `powerbi_summarize` and `powerbi_change_model` say whether Power BI
  refused the DAX for its syntax, an unknown name or a timeout, as `(DAX error: <kind>)` in our own words; the gateway
  exports `daxErrorOfText` for a host that words it its own way.
- Breaking: `powerbi_change_model` no longer takes `checkDax` (sending it is now an input error): only the host can turn the DAX check off
  (`POWERBI_SKIP_DAX_CHECK` or `skipDaxCheck` in the instance policy).

## 0.3.0

Changing semantic models, partial refreshes and the refresh schedule.

- New read tool `powerbi_model_definition`: how a model is built, read through the Fabric REST API in TMSL form:
  tables, data and calculated columns, measures with their DAX, format strings, display folders, descriptions,
  hierarchies, calculation groups, relationships and translation languages. Security roles are only counted; data
  sources and queries are not shown.
- New write tool `powerbi_change_model` (batch, up to 50 rows): create, update, rename, move and delete measures;
  create, update, rename and delete calculated columns; column and table properties; relationships; hierarchies;
  translations; calculation groups and their items. Every new or changed measure and calculated column is checked by
  Power BI with a DAX query first, the whole batch is written in one request, and what the server never changes
  (security roles, data sources, queries, partitions, data columns, perspectives, model settings) is compared before
  and after.
- `powerbi_refresh_dataset` can refresh single tables or partitions (`tables`, `type`: an enhanced refresh on a
  Premium, Premium Per User or Fabric capacity).
- New write tool `powerbi_update_refresh_schedule`: on or off, days, times, time zone, mail on failure.
- `POWERBI_DELEGATED_PERMISSIONS` adds `SemanticModel.ReadWrite.All`. `POWERBI_FABRIC_BASE_URL` (default
  `https://api.fabric.microsoft.com/v1`) and `api.fabric.microsoft.com` in the allowed hosts.
- The tool catalog's `upstream` entries name `api: 'fabric'` for requests to the Fabric REST API.

## 0.2.0

Chart-ready data for charts and maps.

- New read tool `powerbi_chart_data`: measures shaped for a chart or a map. Every field is described (role, data
  type, source, kind of place, unit); countries get ISO 3166-1 two- and three-letter codes on an exact match;
  time series by day, week, month, quarter or year with every period present; hierarchy subtotals; top N plus
  "Other"; previous period or previous year with the change; one measure against another; suggested views. Every
  value is computed by Power BI as the signed-in person.

## 0.1.1

Fixes from the review of 0.1.0 (#10), and two exports for a host.

- `powerbi_summarize`: the end date `to` is inclusive also on a column with date and time (`< DATE(...) + 1`).
- `powerbi_summarize`: with `topN`, `orderBy` or `order` the DAX itself has `ORDER BY`, so the first rows are the
  right ones also when the answer is cut at 10,000 rows.
- `powerbi_list_workspaces` says `complete: false` when the list stops at 5,000 workspaces, and `powerbi_find` is
  then not complete either.
- `./gateway` exports `POWERBI_DELEGATED_PERMISSIONS`, `POWERBI_RESOURCE` and `QUERY_NOT_ACCEPTED`.

## 0.1.0

First version, built from the MCP server template.

- Acts as one person: a Microsoft Entra access token for the Power BI REST API
  (delegated), sent as `Authorization: Bearer` to `api.powerbi.com` only. The
  person's own rights in Power BI and the models' row-level security apply.
- Read tools, each with a fixed answer form: `powerbi_list_workspaces`,
  `powerbi_list_reports`, `powerbi_report_pages`, `powerbi_list_datasets`,
  `powerbi_get_dataset`, `powerbi_find` (across workspaces, with a limit and a
  `complete` flag), `powerbi_model_columns` (`COLUMNSTATISTICS()`),
  `powerbi_summarize` (SUMMARIZECOLUMNS built from names, every name and value
  quoted), `powerbi_query` (one DAX query, marked `broad`),
  `powerbi_refresh_history` and `powerbi_refresh_schedule`.
- Write tool `powerbi_refresh_dataset`: starts a refresh without a mail from
  Power BI and returns Power BI's request id when it is a GUID.
- Read-only tools get a client whose only POST is a DAX query to an
  `executeQueries` path.
- Errors in our own words by status (401: sign in again; 403: Build permission
  and the tenant setting; 429: the per-minute and daily limits). A DAX error
  inside a successful answer becomes a fixed text, never Power BI's message.
