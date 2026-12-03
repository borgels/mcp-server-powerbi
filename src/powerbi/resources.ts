import { z } from 'zod/v4';
import { encodePathParam } from '../path-params.js';
import type { UpstreamClient } from './client.js';

/**
 * Workspaces, reports, report pages and semantic models (datasets) the signed-in person can see, in a fixed form.
 * Power BI's REST API (https://learn.microsoft.com/en-us/rest/api/power-bi/) answers lists as `{ value: [...] }`.
 * Conventions: ids as strings, timestamps ISO 8601 as Power BI gives them, `null` for a value not given, an object at
 * the root.
 */

export const GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;

/** A Power BI id: a GUID. Letters, digits and hyphens only, so it is always one safe path segment. */
const ID = /^[A-Za-z0-9][A-Za-z0-9-]{0,99}$/;

export const idSchema = (what: string) =>
  z.string().trim().regex(ID, `${what} must be a Power BI id (a GUID)`);

/** The path prefix of a workspace, or of the person's own "My workspace" when none is given. */
export function workspacePath(workspaceId: string | undefined): string {
  return workspaceId === undefined ? '' : `/groups/${encodePathParam(workspaceId, 'workspaceId')}`;
}

export function datasetPath(workspaceId: string | undefined, datasetId: string): string {
  return `${workspacePath(workspaceId)}/datasets/${encodePathParam(datasetId, 'datasetId')}`;
}

type Raw = Record<string, unknown>;

export function asObject(value: unknown): Raw {
  return value && typeof value === 'object' && !Array.isArray(value) ? (value as Raw) : {};
}

/** The `value` array of a Power BI list answer; anything else is an empty list. */
export function listOf(answer: unknown): Raw[] {
  const value = asObject(answer).value;
  return Array.isArray(value) ? value.map(asObject) : [];
}

export function text(value: unknown): string | null {
  if (typeof value === 'string' && value.trim() !== '') return value.trim();
  if (typeof value === 'number' && Number.isFinite(value)) return String(value);
  return null;
}

function bool(value: unknown): boolean | null {
  return typeof value === 'boolean' ? value : null;
}

function contains(name: string | null, needle: string | undefined): boolean {
  if (needle === undefined) return true;
  return name !== null && name.toLowerCase().includes(needle.toLowerCase());
}

// ---- Workspaces ----

const workspaceShape = z.strictObject({
  id: z.string(),
  name: z.string().nullable(),
  type: z.string().nullable().describe('Workspace or PersonalGroup, as Power BI names it.'),
  isReadOnly: z.boolean().nullable(),
  isOnDedicatedCapacity: z.boolean().nullable().describe('True on a Premium or Fabric capacity.'),
});

export const workspacesOutputShape = {
  workspaces: z.array(workspaceShape),
  count: z.number().int(),
  complete: z.boolean().describe('False when the list stops at 5000 workspaces and there may be more: narrow with nameContains.'),
};

function workspace(raw: Raw) {
  return {
    id: text(raw.id) ?? '',
    name: text(raw.name),
    type: text(raw.type),
    isReadOnly: bool(raw.isReadOnly),
    isOnDedicatedCapacity: bool(raw.isOnDedicatedCapacity),
  };
}

export const MAX_WORKSPACES = 5000;

export async function listWorkspaces(client: UpstreamClient, input: { nameContains?: string }) {
  const answer = await client.get('/groups', { $top: MAX_WORKSPACES });
  const raw = listOf(answer);
  const workspaces = raw.map(workspace).filter(item => item.id !== '' && contains(item.name, input.nameContains));
  // Power BI gives at most $top workspaces; a full page may have more behind it.
  return { workspaces, count: workspaces.length, complete: raw.length < MAX_WORKSPACES };
}

// ---- Reports ----

const reportShape = z.strictObject({
  id: z.string(),
  name: z.string().nullable(),
  workspaceId: z.string().nullable().describe('null: the person\'s own "My workspace".'),
  datasetId: z.string().nullable().describe('The semantic model the report reads.'),
  datasetWorkspaceId: z.string().nullable(),
  reportType: z.string().nullable().describe('PowerBIReport or PaginatedReport.'),
  webUrl: z.string().nullable(),
});

export const reportsOutputShape = {
  reports: z.array(reportShape),
  count: z.number().int(),
};

function report(raw: Raw, workspaceId: string | undefined) {
  return {
    id: text(raw.id) ?? '',
    name: text(raw.name),
    workspaceId: workspaceId ?? null,
    datasetId: text(raw.datasetId),
    datasetWorkspaceId: text(raw.datasetWorkspaceId),
    reportType: text(raw.reportType),
    webUrl: text(raw.webUrl),
  };
}

export async function listReports(client: UpstreamClient, input: { workspaceId?: string; nameContains?: string }) {
  const answer = await client.get(`${workspacePath(input.workspaceId)}/reports`);
  const reports = listOf(answer)
    .map(raw => report(raw, input.workspaceId))
    .filter(item => item.id !== '' && contains(item.name, input.nameContains));
  return { reports, count: reports.length };
}

// ---- Report pages ----

export const pagesOutputShape = {
  reportId: z.string(),
  pages: z.array(
    z.strictObject({
      name: z.string().nullable().describe('The page\'s internal name.'),
      displayName: z.string().nullable().describe('The page title shown in the report.'),
      order: z.number().int().nullable(),
    }),
  ),
};

export async function reportPages(client: UpstreamClient, input: { workspaceId?: string; reportId: string }) {
  const answer = await client.get(
    `${workspacePath(input.workspaceId)}/reports/${encodePathParam(input.reportId, 'reportId')}/pages`,
  );
  const pages = listOf(answer).map(raw => ({
    name: text(raw.name),
    displayName: text(raw.displayName),
    order: typeof raw.order === 'number' && Number.isInteger(raw.order) ? raw.order : null,
  }));
  pages.sort((a, b) => (a.order ?? Number.MAX_SAFE_INTEGER) - (b.order ?? Number.MAX_SAFE_INTEGER));
  return { reportId: input.reportId, pages };
}

// ---- Semantic models (datasets) ----

const datasetFields = {
  id: z.string(),
  name: z.string().nullable(),
  workspaceId: z.string().nullable().describe('null: the person\'s own "My workspace".'),
  configuredBy: z.string().nullable().describe('The owner of the model in Power BI.'),
  isRefreshable: z.boolean().nullable(),
  hasRowLevelSecurity: z
    .boolean()
    .nullable()
    .describe('True when the model has row-level security: people may see different numbers for the same query.'),
  targetStorageMode: z.string().nullable().describe('Abf (import), PremiumFiles, DirectQuery, ...'),
  createdDate: z.string().nullable(),
  webUrl: z.string().nullable(),
};

export const datasetOutputShape = datasetFields;

export const datasetsOutputShape = {
  datasets: z.array(z.strictObject(datasetFields)),
  count: z.number().int(),
};

function dataset(raw: Raw, workspaceId: string | undefined) {
  return {
    id: text(raw.id) ?? '',
    name: text(raw.name),
    workspaceId: workspaceId ?? null,
    configuredBy: text(raw.configuredBy),
    isRefreshable: bool(raw.isRefreshable),
    hasRowLevelSecurity: bool(raw.isEffectiveIdentityRequired),
    targetStorageMode: text(raw.targetStorageMode),
    createdDate: text(raw.createdDate),
    webUrl: text(raw.webUrl),
  };
}

export async function listDatasets(client: UpstreamClient, input: { workspaceId?: string; nameContains?: string }) {
  const answer = await client.get(`${workspacePath(input.workspaceId)}/datasets`);
  const datasets = listOf(answer)
    .map(raw => dataset(raw, input.workspaceId))
    .filter(item => item.id !== '' && contains(item.name, input.nameContains));
  return { datasets, count: datasets.length };
}

export async function getDataset(client: UpstreamClient, input: { workspaceId?: string; datasetId: string }) {
  const raw = asObject(await client.get(datasetPath(input.workspaceId, input.datasetId)));
  const result = dataset(raw, input.workspaceId);
  return { ...result, id: result.id || input.datasetId };
}

// ---- Find by name across workspaces ----

export const DEFAULT_FIND_WORKSPACES = 50;
export const MAX_FIND_WORKSPACES = 200;

const matchShape = z.strictObject({
  kind: z.enum(['report', 'dataset']),
  id: z.string(),
  name: z.string().nullable(),
  workspaceId: z.string().nullable().describe('null: the person\'s own "My workspace".'),
  workspaceName: z.string().nullable(),
  datasetId: z.string().nullable().describe('For a report: the semantic model it reads. For a model: its own id.'),
  webUrl: z.string().nullable(),
});

export const findOutputShape = {
  matches: z.array(matchShape),
  workspacesTotal: z.number().int().describe('Workspaces the person can see.'),
  workspacesSearched: z.number().int().describe('Workspaces searched, besides "My workspace".'),
  workspacesFailed: z.number().int().describe('Workspaces that could not be read (no access or an error).'),
  complete: z.boolean().describe('False when not every workspace was searched: narrow with workspaceNameContains.'),
};

type Match = z.infer<typeof matchShape>;

export async function find(
  client: UpstreamClient,
  input: { name: string; workspaceNameContains?: string; maxWorkspaces?: number },
) {
  const limit = input.maxWorkspaces ?? DEFAULT_FIND_WORKSPACES;
  const listed = await listWorkspaces(client, { nameContains: input.workspaceNameContains });
  const all = listed.workspaces;
  const searched = all.slice(0, limit);
  const scopes: Array<{ id?: string; name: string | null }> = [
    ...(input.workspaceNameContains === undefined ? [{ name: 'My workspace' }] : []),
    ...searched.map(item => ({ id: item.id, name: item.name })),
  ];
  let failed = 0;
  const matches: Match[] = [];
  // One workspace at a time per kind; the client limits how many requests run at once.
  const results = await Promise.all(
    scopes.map(async scope => {
      try {
        const [reports, datasets] = await Promise.all([
          listReports(client, { workspaceId: scope.id, nameContains: input.name }),
          listDatasets(client, { workspaceId: scope.id, nameContains: input.name }),
        ]);
        return { scope, reports: reports.reports, datasets: datasets.datasets };
      } catch {
        failed += 1;
        return { scope, reports: [], datasets: [] };
      }
    }),
  );
  for (const { scope, reports, datasets } of results) {
    for (const item of reports) {
      matches.push({
        kind: 'report',
        id: item.id,
        name: item.name,
        workspaceId: item.workspaceId,
        workspaceName: scope.name,
        datasetId: item.datasetId,
        webUrl: item.webUrl,
      });
    }
    for (const item of datasets) {
      matches.push({
        kind: 'dataset',
        id: item.id,
        name: item.name,
        workspaceId: item.workspaceId,
        workspaceName: scope.name,
        datasetId: item.id,
        webUrl: item.webUrl,
      });
    }
  }
  return {
    matches,
    workspacesTotal: all.length,
    workspacesSearched: searched.length,
    workspacesFailed: failed,
    complete: listed.complete && searched.length === all.length && failed === 0,
  };
}
