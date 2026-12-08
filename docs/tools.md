# Tools

Every tool the server offers, and what Power BI requires. The write tools run only when writes are on ([configuration.md](configuration.md#access-control)).

## Rules

- Acts as one person: it uses that person's Microsoft Entra access token (delegated), so their own rights in Power BI and the models' row-level security apply.
- Read-only by default; writes (model changes, refreshes, the refresh schedule) are opt-in per instance.
- Model changes are checked by Power BI before they are written (every new or changed DAX expression is run as a query), are written in one request so a batch is carried out together or not at all, and never touch security roles, data sources, queries, partitions or model settings.
- One access token per server instance; the server does no per-user authorization itself (see [security.md](security.md#security-model)).

## Tool list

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
