import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { z } from 'zod/v4';
import {
  READ_TOOL_ANNOTATIONS,
  REFRESH_TOOL_ANNOTATIONS,
  SCHEDULE_TOOL_ANNOTATIONS,
  UNTRUSTED_CONTENT_NOTE,
  UNTRUSTED_RESULT_NOTE,
  WRITE_TOOL_ANNOTATIONS,
} from '../powerbi/annotations.js';
import { assertAuditLogWritable, auditTarget, newRequestId, writeAuditEvent } from '../powerbi/audit.js';
import { readOnlyClient, type UpstreamClient } from '../powerbi/client.js';
import type { ActAs } from '../act-as.js';
import { formatUnknownError, type SecretRedactor } from '../errors.js';
import {
  DEFAULT_FIND_WORKSPACES,
  MAX_FIND_WORKSPACES,
  datasetOutputShape,
  datasetsOutputShape,
  find,
  findOutputShape,
  getDataset,
  idSchema,
  listDatasets,
  listReports,
  listWorkspaces,
  pagesOutputShape,
  reportPages,
  reportsOutputShape,
  workspacesOutputShape,
} from '../powerbi/resources.js';
import {
  DEFAULT_MAX_ROWS,
  MAX_QUERY_LENGTH,
  MAX_ROWS,
  modelColumns,
  modelColumnsOutputShape,
  queryOutputShape,
  runQuery,
  summarize,
  summarizeInputShape,
  summarizeOutputShape,
} from '../powerbi/dax.js';
import { chartData, chartInputShape, chartOutputShape } from '../powerbi/chart.js';
import {
  DEFAULT_HISTORY,
  MAX_HISTORY,
  refreshHistory,
  refreshHistoryOutputShape,
  refreshSchedule,
  refreshScheduleOutputShape,
  startRefresh,
  startRefreshInputShape,
  startRefreshOutputShape,
  updateRefreshSchedule,
  updateScheduleInputShape,
} from '../powerbi/refresh.js';
import {
  changeModel,
  changeModelInputShape,
  changeModelOutputShape,
  MAX_MODEL_CHANGES,
  modelDefinition,
  modelDefinitionInputShape,
  modelDefinitionOutputShape,
} from '../powerbi/model.js';
import { batchChangedNothing, batchSummary, type BatchOutcome } from '../batch.js';
import { checkInputPolicy, checkToolPolicy, isToolDisabled, redactInScope, runInCallScope, validatePolicyConfig } from '../powerbi/policy.js';


type ToolAnnotations =
  | typeof READ_TOOL_ANNOTATIONS
  | typeof WRITE_TOOL_ANNOTATIONS
  | typeof REFRESH_TOOL_ANNOTATIONS
  | typeof SCHEDULE_TOOL_ANNOTATIONS;

/**
 * One upstream request a tool may make: `read` or `write`, the HTTP method
 * and the path template relative to the base URL (`{name}` marks a
 * caller-supplied segment). Published in the gateway tool catalog so a host
 * can see what each tool touches; keep it in step with the handler.
 */
export interface UpstreamOperation {
  access: 'read' | 'write';
  method: 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE';
  path: string;
  /** The API the path is on: the Power BI REST API (default) or the Fabric REST API (https://api.fabric.microsoft.com/v1). */
  api?: 'fabric';
}

/** A client that carries the redactor of its instance (PowerbiClient does). */
export interface RedactingClient extends UpstreamClient {
  readonly redactor: SecretRedactor;
}

/**
 * One definition per tool, shared by the MCP server and the gateway entry
 * point: same input schema, same handler, same policy and audit path.
 */
export interface ToolDefinition<S extends z.ZodRawShape = z.ZodRawShape> {
  /** MCP tool name (`powerbi_*`). The gateway exposes it without the prefix. */
  name: string;
  title: string;
  description: string;
  inputShape: S;
  /** Strict object built from inputShape: unknown arguments are rejected. */
  inputSchema: z.ZodObject;
  /**
   * The fixed form of the tool's answer (MCP outputSchema), when it has one: the handler maps the vendor's response
   * into exactly this shape (src/powerbi/resources.ts and src/powerbi/dax.ts are the examples). Declared on the MCP
   * server's tool and in the gateway catalog; an answer that does not fit is never refused, it goes on as text only
   * (mcpToolResult). Leave it out for a tool that passes the vendor's data on as it is.
   */
  outputShape?: z.ZodRawShape;
  /** Strict object built from outputShape. */
  outputSchema?: z.ZodObject;
  annotations: ToolAnnotations;
  /** Whether the result carries upstream content (vs. server metadata). */
  returnsUpstreamContent: boolean;
  /** Short human-readable summary used by the gateway result text. */
  summary: string;
  /** Every upstream request the handler may make. */
  upstream: readonly UpstreamOperation[];
  /**
   * True when the tool can read more than its name says: anything in the
   * system, chosen by the input (a generic get-by-path, a raw query).
   * Published as `broad` in the gateway catalog, so a host that grants tools
   * per role gives it only to roles that may read everything. Default false.
   */
  broad?: boolean;
  /**
   * A batch tool (src/batch.ts): its input has `items` with 1 to `maxItems` rows, and its answer one outcome per row.
   * `itemLogFields` names the fields of a row that a host may log per row before the call (ids and numbers, never
   * free text). Published as `batch` in the gateway catalog.
   */
  batch?: { maxItems: number; itemLogFields: readonly string[] };
  /**
   * Read-only tools (readOnlyHint) receive a client view that refuses
   * non-GET requests, so a mis-annotated tool cannot write.
   */
  handler: (client: UpstreamClient, input: z.infer<z.ZodObject<S>>) => Promise<unknown>;
}

function defineTool<S extends z.ZodRawShape>(definition: Omit<ToolDefinition<S>, 'inputSchema' | 'outputSchema'>): ToolDefinition {
  const description = definition.returnsUpstreamContent
    ? `${definition.description} ${UNTRUSTED_CONTENT_NOTE}`
    : definition.description;
  return {
    ...definition,
    description,
    inputSchema: z.strictObject(definition.inputShape),
    ...(definition.outputShape ? { outputSchema: z.strictObject(definition.outputShape) } : {}),
  } as unknown as ToolDefinition;
}

const workspaceIdInput = idSchema('workspaceId')
  .optional()
  .describe('Workspace id (a GUID). Leave out for the person\'s own "My workspace".');
const datasetIdInput = idSchema('datasetId').describe('Semantic model (dataset) id, a GUID.');
const nameContainsInput = z.string().trim().min(1).max(200).optional().describe('Only those whose name contains this text (case-insensitive).');
const maxRowsInput = z
  .number()
  .int()
  .min(1)
  .max(MAX_ROWS)
  .optional()
  .describe(`Most rows to return (default ${DEFAULT_MAX_ROWS}, at most ${MAX_ROWS}). Aggregate in DAX rather than reading many rows.`);

/** Every request a DAX tool makes: Execute Queries, with or without a workspace. */
const EXECUTE_QUERIES: readonly UpstreamOperation[] = [
  { access: 'read', method: 'POST', path: '/groups/{workspaceId}/datasets/{datasetId}/executeQueries' },
  { access: 'read', method: 'POST', path: '/datasets/{datasetId}/executeQueries' },
];

/** A model's workspace, required where the Fabric REST API is used: it has no "My workspace" shortcut. */
const modelWorkspaceIdInput = idSchema('workspaceId').describe(
  'Workspace id (a GUID) of the semantic model, as powerbi_list_workspaces or powerbi_find gives it.',
);

/** Reading a model definition through the Fabric REST API: the request, and polling a long-running one. */
const GET_DEFINITION: readonly UpstreamOperation[] = [
  { access: 'read', method: 'POST', path: '/workspaces/{workspaceId}/semanticModels/{datasetId}/getDefinition', api: 'fabric' },
  { access: 'read', method: 'GET', path: '/operations/{operationId}', api: 'fabric' },
  { access: 'read', method: 'GET', path: '/operations/{operationId}/result', api: 'fabric' },
];

export const POWERBI_TOOLS: ToolDefinition[] = [
  defineTool({
    name: 'powerbi_list_workspaces',
    title: 'List workspaces (Power BI)',
    description: 'List the Power BI workspaces the signed-in person can see, optionally filtered by name.',
    inputShape: { nameContains: nameContainsInput },
    outputShape: workspacesOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Listed workspaces.',
    upstream: [{ access: 'read', method: 'GET', path: '/groups' }],
    handler: async (client, input) => listWorkspaces(client, input),
  }),
  defineTool({
    name: 'powerbi_list_reports',
    title: 'List reports (Power BI)',
    description:
      'List the reports in a workspace (or in "My workspace"), with the semantic model each report reads. Use the datasetId to query the numbers behind a report.',
    inputShape: { workspaceId: workspaceIdInput, nameContains: nameContainsInput },
    outputShape: reportsOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Listed reports.',
    upstream: [
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/reports' },
      { access: 'read', method: 'GET', path: '/reports' },
    ],
    handler: async (client, input) => listReports(client, input),
  }),
  defineTool({
    name: 'powerbi_report_pages',
    title: 'Report pages (Power BI)',
    description: 'List the pages of a report, in the order they are shown, to see what the report covers.',
    inputShape: {
      workspaceId: workspaceIdInput,
      reportId: idSchema('reportId').describe('Report id, a GUID.'),
    },
    outputShape: pagesOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Listed report pages.',
    upstream: [
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/reports/{reportId}/pages' },
      { access: 'read', method: 'GET', path: '/reports/{reportId}/pages' },
    ],
    handler: async (client, input) => reportPages(client, input),
  }),
  defineTool({
    name: 'powerbi_list_datasets',
    title: 'List semantic models (Power BI)',
    description: 'List the semantic models (datasets) in a workspace (or in "My workspace"): owner, refreshable, row-level security.',
    inputShape: { workspaceId: workspaceIdInput, nameContains: nameContainsInput },
    outputShape: datasetsOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Listed semantic models.',
    upstream: [
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/datasets' },
      { access: 'read', method: 'GET', path: '/datasets' },
    ],
    handler: async (client, input) => listDatasets(client, input),
  }),
  defineTool({
    name: 'powerbi_get_dataset',
    title: 'Get semantic model (Power BI)',
    description: 'Get one semantic model (dataset): name, owner, whether it can be refreshed and whether it has row-level security.',
    inputShape: { workspaceId: workspaceIdInput, datasetId: datasetIdInput },
    outputShape: datasetOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Fetched semantic model.',
    upstream: [
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/datasets/{datasetId}' },
      { access: 'read', method: 'GET', path: '/datasets/{datasetId}' },
    ],
    handler: async (client, input) => getDataset(client, input),
  }),
  defineTool({
    name: 'powerbi_find',
    title: 'Find reports and models (Power BI)',
    description: `Find reports and semantic models by name across the workspaces the person can see and "My workspace". Searches at most ${MAX_FIND_WORKSPACES} workspaces (default ${DEFAULT_FIND_WORKSPACES}); the answer says whether every workspace was searched.`,
    inputShape: {
      name: z.string().trim().min(1).max(200).describe('Text the report or model name contains (case-insensitive), e.g. "sales".'),
      workspaceNameContains: nameContainsInput.describe('Only search workspaces whose name contains this text.'),
      maxWorkspaces: z
        .number()
        .int()
        .min(1)
        .max(MAX_FIND_WORKSPACES)
        .optional()
        .describe(`Most workspaces to search (default ${DEFAULT_FIND_WORKSPACES}).`),
    },
    outputShape: findOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Searched reports and semantic models.',
    upstream: [
      { access: 'read', method: 'GET', path: '/groups' },
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/reports' },
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/datasets' },
      { access: 'read', method: 'GET', path: '/reports' },
      { access: 'read', method: 'GET', path: '/datasets' },
    ],
    handler: async (client, input) => find(client, input),
  }),
  defineTool({
    name: 'powerbi_model_columns',
    title: 'Model tables, columns and measures (Power BI)',
    description:
      'List the tables, columns, measures (format, folder, description; the DAX only for people who may change the model) and relationships of a semantic model, to write a DAX query or a summary. Needs only permission to query the model, not to change it. measuresListed is false when Power BI does not list measures for this person and model: then use the names shown in the report.',
    inputShape: { workspaceId: workspaceIdInput, datasetId: datasetIdInput },
    outputShape: modelColumnsOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Listed model tables, columns and measures.',
    upstream: EXECUTE_QUERIES,
    handler: async (client, input) => modelColumns(client, input),
  }),
  defineTool({
    name: 'powerbi_summarize',
    title: 'Summarize measures (Power BI)',
    description:
      'Compute measures of a semantic model grouped by columns, with filters on values or a date range, optionally the top N: for example sales by month and region this year. Built from names, not DAX: give the measure, table and column names as they are in the model. Row-level security applies to the person.',
    inputShape: { workspaceId: workspaceIdInput, datasetId: datasetIdInput, ...summarizeInputShape, maxRows: maxRowsInput },
    outputShape: summarizeOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Summarized measures.',
    upstream: EXECUTE_QUERIES,
    handler: async (client, input) => summarize(client, input),
  }),
  defineTool({
    name: 'powerbi_chart_data',
    title: 'Chart-ready data (Power BI)',
    description:
      'Compute measures of a semantic model shaped for a chart or a map, to draw it yourself: every field described (time, dimension, measure, data type, unit), countries with ISO 3166-1 two- and three-letter codes for a choropleth or heat map, regions, cities, postal codes and coordinates marked, a time series by day, week, month, quarter or year with empty periods as null, a hierarchy with subtotals (treemap, sunburst), the top N plus "Other", the previous period or year with the change, and one measure against another (actual against budget). suggestedViews names views that fit. Built from names, not DAX; Power BI computes every value. Row-level security applies to the person.',
    inputShape: { workspaceId: workspaceIdInput, datasetId: datasetIdInput, ...chartInputShape, maxRows: maxRowsInput },
    outputShape: chartOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Computed chart-ready data.',
    upstream: EXECUTE_QUERIES,
    handler: async (client, input) => chartData(client, input),
  }),
  defineTool({
    name: 'powerbi_query',
    title: 'Run a DAX query (Power BI)',
    description:
      'Run one DAX query (EVALUATE ...) against a semantic model and get the rows. Use for what powerbi_summarize cannot express, for example a scenario with DEFINE MEASURE. Needs Read and Build permission on the model; row-level security applies to the person. Aggregate in the query: at most 100,000 rows per query.',
    inputShape: {
      workspaceId: workspaceIdInput,
      datasetId: datasetIdInput,
      query: z.string().trim().min(1).max(MAX_QUERY_LENGTH).describe('One DAX query, e.g. EVALUATE SUMMARIZECOLUMNS(...).'),
      maxRows: maxRowsInput,
    },
    outputShape: queryOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Ran DAX query.',
    upstream: EXECUTE_QUERIES,
    broad: true,
    handler: async (client, input) => runQuery(client, input),
  }),
  defineTool({
    name: 'powerbi_refresh_history',
    title: 'Refresh history (Power BI)',
    description: 'The latest refreshes of a semantic model: when they ran, whether they completed or failed, and why a refresh failed.',
    inputShape: {
      workspaceId: workspaceIdInput,
      datasetId: datasetIdInput,
      top: z.number().int().min(1).max(MAX_HISTORY).optional().describe(`How many refreshes, newest first (default ${DEFAULT_HISTORY}).`),
    },
    outputShape: refreshHistoryOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Fetched refresh history.',
    upstream: [
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/datasets/{datasetId}/refreshes' },
      { access: 'read', method: 'GET', path: '/datasets/{datasetId}/refreshes' },
    ],
    handler: async (client, input) => refreshHistory(client, input),
  }),
  defineTool({
    name: 'powerbi_refresh_schedule',
    title: 'Refresh schedule (Power BI)',
    description: 'When a semantic model is refreshed automatically: on or off, weekdays, times and time zone.',
    inputShape: { workspaceId: workspaceIdInput, datasetId: datasetIdInput },
    outputShape: refreshScheduleOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Fetched refresh schedule.',
    upstream: [
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/datasets/{datasetId}/refreshSchedule' },
      { access: 'read', method: 'GET', path: '/datasets/{datasetId}/refreshSchedule' },
    ],
    handler: async (client, input) => refreshSchedule(client, input),
  }),
  defineTool({
    name: 'powerbi_refresh_dataset',
    title: 'Refresh a semantic model (Power BI)',
    description:
      'Start a refresh of a semantic model now, so it loads its data again from its sources: the whole model, or only some tables or partitions (tables, on a Premium, Premium Per User or Fabric capacity). Changes nothing else. Power BI allows 8 on-demand refreshes per model per day on Pro (48 on Premium or Fabric capacity). Follow it with powerbi_refresh_history. Requires write access on this instance.',
    inputShape: { workspaceId: workspaceIdInput, datasetId: datasetIdInput, ...startRefreshInputShape },
    outputShape: startRefreshOutputShape,
    annotations: REFRESH_TOOL_ANNOTATIONS,
    returnsUpstreamContent: false,
    summary: 'Started a refresh.',
    upstream: [
      { access: 'write', method: 'POST', path: '/groups/{workspaceId}/datasets/{datasetId}/refreshes' },
      { access: 'write', method: 'POST', path: '/datasets/{datasetId}/refreshes' },
    ],
    handler: async (client, input) => startRefresh(client, input),
  }),
  defineTool({
    name: 'powerbi_update_refresh_schedule',
    title: 'Change the refresh schedule (Power BI)',
    description:
      'Change when a semantic model is refreshed automatically: on or off, weekdays, times, time zone, and whether the owner gets a mail when a refresh fails. Only the fields given are changed. Answers with the schedule as it is afterwards. Requires write access on this instance.',
    inputShape: { workspaceId: workspaceIdInput, datasetId: datasetIdInput, ...updateScheduleInputShape },
    outputShape: refreshScheduleOutputShape,
    annotations: SCHEDULE_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Changed the refresh schedule.',
    upstream: [
      { access: 'write', method: 'PATCH', path: '/groups/{workspaceId}/datasets/{datasetId}/refreshSchedule' },
      { access: 'write', method: 'PATCH', path: '/datasets/{datasetId}/refreshSchedule' },
      { access: 'read', method: 'GET', path: '/groups/{workspaceId}/datasets/{datasetId}/refreshSchedule' },
      { access: 'read', method: 'GET', path: '/datasets/{datasetId}/refreshSchedule' },
    ],
    handler: async (client, input) => updateRefreshSchedule(client, input),
  }),
  defineTool({
    name: 'powerbi_model_definition',
    title: 'Model measures, columns and relationships (Power BI)',
    description:
      'Read how a semantic model is built: its tables with columns (data and calculated, with their DAX), measures with their DAX, format strings, display folders and descriptions, hierarchies, calculation groups, relationships and translation languages. Use it before changing the model with powerbi_change_model. Security roles are only counted; data sources and queries are not shown. Power BI only gives the definition to a person with Write permission on the model.',
    inputShape: { workspaceId: modelWorkspaceIdInput, datasetId: datasetIdInput, ...modelDefinitionInputShape },
    outputShape: modelDefinitionOutputShape,
    annotations: READ_TOOL_ANNOTATIONS,
    returnsUpstreamContent: true,
    summary: 'Read the model definition.',
    upstream: GET_DEFINITION,
    handler: async (client, input) => modelDefinition(client, input),
  }),
  defineTool({
    name: 'powerbi_change_model',
    title: 'Change a semantic model (Power BI)',
    description: [
      `Make up to ${MAX_MODEL_CHANGES} changes to one semantic model in one call, carried out together or not at all:`,
      'create, update, rename, move or delete measures; create, update, rename or delete calculated columns; format strings, display folders, descriptions, hiding, sorting and data categories of columns and tables;',
      'create, update or delete relationships; create or delete hierarchies; translations of names, descriptions and display folders;',
      'create calculation groups and add, change or delete their items.',
      'Every new or changed measure and calculated column is first checked by Power BI with a DAX query, and nothing is written if one is not accepted.',
      'It never changes security roles, data sources, queries, partitions or model settings, never deletes a table or a data column, and never deletes data.',
      'Renaming updates references in the model; report visuals that use the old name must be updated in the report.',
      'Read the model with powerbi_model_definition first. Needs Write permission on the model. Requires write access on this instance.',
    ].join(' '),
    inputShape: { workspaceId: modelWorkspaceIdInput, datasetId: datasetIdInput, ...changeModelInputShape },
    outputShape: changeModelOutputShape,
    annotations: WRITE_TOOL_ANNOTATIONS,
    returnsUpstreamContent: false,
    summary: 'Changed the semantic model.',
    batch: { maxItems: MAX_MODEL_CHANGES, itemLogFields: ['action', 'table', 'name', 'group'] },
    upstream: [
      ...GET_DEFINITION,
      ...EXECUTE_QUERIES,
      { access: 'write', method: 'POST', path: '/workspaces/{workspaceId}/semanticModels/{datasetId}/updateDefinition', api: 'fabric' },
    ],
    handler: async (client, input) => changeModel(client, input),
  }),
];

/** The answer of a batch tool, as its handler returns it (src/batch.ts). */
export function asBatchOutcome(tool: ToolDefinition, data: unknown): BatchOutcome | undefined {
  if (!tool.batch || typeof data !== 'object' || data === null) return undefined;
  const outcome = data as Partial<BatchOutcome>;
  return Array.isArray(outcome.items) && typeof outcome.total === 'number' ? (outcome as BatchOutcome) : undefined;
}

export function findTool(name: string): ToolDefinition | undefined {
  return POWERBI_TOOLS.find(tool => tool.name === name);
}

/** Validate the tool policy environment. Cheap; runs for every server instance. */
export function validateToolConfig(): void {
  validatePolicyConfig(POWERBI_TOOLS.map(tool => tool.name));
}

/**
 * Startup checks for entry points (transports, gateway): tool policy plus a
 * writable audit log. The audit check is not repeated per HTTP request, so
 * read tools keep working if the log becomes unwritable later; write tools
 * then fail closed when their start record cannot be written.
 */
export function validateStartupConfig(): void {
  validateToolConfig();
  assertAuditLogWritable();
}

/** Tools enabled on this instance (POWERBI_DISABLED_TOOLS removes them entirely). */
export function enabledTools(): ToolDefinition[] {
  return POWERBI_TOOLS.filter(tool => !isToolDisabled(tool.name));
}

export function registerTools(server: McpServer, client: RedactingClient): void {
  validateToolConfig();
  for (const tool of enabledTools()) {
    server.registerTool(
      tool.name,
      {
        title: tool.title,
        description: tool.description,
        inputSchema: tool.inputSchema,
        ...(tool.outputSchema ? { outputSchema: tool.outputSchema } : {}),
        annotations: tool.annotations,
      },
      async (input: Record<string, unknown>) => {
        try {
          // In a scope with this server's redactor, like a gateway call: audit records and context are redacted.
          return mcpToolResult(tool, await runInCallScope({ redactor: client.redactor }, () => executeTool(tool, client, input)));
        } catch (error) {
          // Central redaction with this instance's secrets: no error text reaches the client unredacted.
          return {
            isError: true,
            content: [{ type: 'text' as const, text: formatUnknownError(error, client.redactor) }],
          };
        }
      },
    );
  }
}

/** Optional call context supplied by an embedding host. */
export interface CallContext {
  /** Caller identity, recorded in audit events. */
  caller?: string;
  /** Request id to reuse in audit events, for correlation with the host's own log. */
  requestId?: string;
  /**
   * Gateway only: the person to act as, as the host verified them (src/act-as.ts). Never written to audit events.
   * Without it the call runs as the key's own user.
   */
  actAs?: ActAs;
}

function contextString(value: unknown, max: number): string | undefined {
  if (typeof value !== 'string') {
    return undefined;
  }
  // Redacted before it is cut short: a cut key would no longer match the redactor.
  const trimmed = redactInScope(value).trim();
  return trimmed ? trimmed.slice(0, max) : undefined;
}

/** Normalise a host-supplied context; malformed values are ignored. */
export function normaliseCallContext(context: unknown): { requestId: string; caller?: string } {
  const value = (context && typeof context === 'object' ? context : {}) as Record<string, unknown>;
  return {
    requestId: contextString(value.requestId, 200) ?? newRequestId(),
    caller: contextString(value.caller, 320),
  };
}

/**
 * Run one validated tool call through the instance policy and the audit
 * log. Used by both the MCP server and the gateway entry point.
 */
export async function executeTool(
  tool: ToolDefinition,
  client: RedactingClient,
  input: Record<string, unknown>,
  context?: CallContext,
): Promise<unknown> {
  const { requestId, caller } = normaliseCallContext(context);
  // A batch is audited as one call with its number of rows; the outcome per row goes in the finish record as counts.
  const rows = tool.batch && Array.isArray(input.items) ? input.items.length : undefined;
  const target = rows === undefined ? auditTarget(input) : { ...auditTarget(input), items: rows };
  const { redactor } = client;

  const policy = checkToolPolicy(tool.name, tool.annotations.readOnlyHint);
  const inputPolicy = policy.allowed ? checkInputPolicy(tool.name, input) : policy;
  if (!inputPolicy.allowed) {
    await writeAuditEvent(
      { requestId, tool: tool.name, caller, action: 'policy_denied', target, reason: inputPolicy.reason },
      { redactor },
    );
    throw new Error(inputPolicy.reason);
  }

  // Write tools fail closed: no write runs without its start record.
  await writeAuditEvent(
    { requestId, tool: tool.name, caller, action: 'start', target, reason: policy.reason },
    { required: !tool.annotations.readOnlyHint, redactor },
  );
  const startedAt = performance.now();

  try {
    const handlerClient = tool.annotations.readOnlyHint ? readOnlyClient(client, tool.name) : client;
    const result = await tool.handler(handlerClient, input as never);
    const batch = asBatchOutcome(tool, result);
    await writeAuditEvent({
      requestId,
      tool: tool.name,
      caller,
      action: 'finish',
      target: batch ? { ...target, ok: batch.ok, failed: batch.failed, unknown: batch.unknown } : target,
      status: batch && batchChangedNothing(batch) ? 'error' : 'ok',
      durationMs: Math.round(performance.now() - startedAt),
    }, { redactor });
    return result;
  } catch (error) {
    await writeAuditEvent({
      requestId,
      tool: tool.name,
      caller,
      action: 'error',
      target,
      status: 'error',
      durationMs: Math.round(performance.now() - startedAt),
      error,
    }, { redactor });
    throw error;
  }
}

const MAX_REJECTED_FIELDS = 20;
const MAX_REJECTED_FIELD_LENGTH = 64;

/** Audit a call rejected before execution (unknown tool or invalid input); field names only. */
export async function auditRejectedCall(
  toolName: string,
  input: unknown,
  reason: string,
  context?: unknown,
): Promise<void> {
  const { requestId, caller } = normaliseCallContext(context);
  const fields =
    input && typeof input === 'object' && !Array.isArray(input)
      ? Object.keys(input)
          .sort()
          .slice(0, MAX_REJECTED_FIELDS)
          .map(key => redactInScope(key).slice(0, MAX_REJECTED_FIELD_LENGTH))
      : [];
  await writeAuditEvent({
    requestId,
    tool: redactInScope(toolName).slice(0, 100),
    caller,
    action: 'rejected',
    target: { fields },
    reason: redactInScope(reason).slice(0, 200),
  });
}

/** Compact JSON (no pretty-printing): indentation only costs tokens. */
export function compactJson(data: unknown): string {
  return JSON.stringify(data ?? null);
}

/** In front of an answer that did not fit the tool's fixed form: the call went through, the data is below as text. */
export const OUTPUT_NOT_IN_FORM_NOTE =
  "The call succeeded, but the answer did not match the tool's declared output form, so it is given as text only below. Do not repeat the call.";

/**
 * The MCP result of a successful call. A tool with a fixed form returns its data as structuredContent too, after
 * checking it against the form; the JSON text stays first for clients that read only text. An answer that does not fit
 * is never refused: it goes on as text only, behind a note that the call succeeded, marked as an error for the protocol
 * only, because a client that has the form refuses a successful answer without structuredContent (and so does the
 * SDK's own server).
 */
export function mcpToolResult(tool: ToolDefinition, data: unknown) {
  const content: Array<{ type: 'text'; text: string }> = [{ type: 'text', text: compactJson(data) }];
  // A batch says first what happened to its rows (src/batch.ts). It is an error only when every row certainly failed.
  const batch = asBatchOutcome(tool, data);
  if (batch) {
    content.unshift({ type: 'text', text: batchSummary(batch) });
    if (batchChangedNothing(batch)) {
      if (tool.returnsUpstreamContent) content.push({ type: 'text', text: UNTRUSTED_RESULT_NOTE });
      return { isError: true, content };
    }
  }
  if (tool.returnsUpstreamContent) {
    content.push({ type: 'text', text: UNTRUSTED_RESULT_NOTE });
  }
  if (!tool.outputSchema) return { content };
  if (!tool.outputSchema.safeParse(data).success) {
    return { isError: true, content: [{ type: 'text' as const, text: OUTPUT_NOT_IN_FORM_NOTE }, ...content] };
  }
  return { content, structuredContent: data as Record<string, unknown> };
}
