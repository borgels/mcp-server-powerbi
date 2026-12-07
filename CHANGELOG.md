# Changelog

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
