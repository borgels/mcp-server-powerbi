# Changelog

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
