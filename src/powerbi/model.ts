import { randomUUID } from 'node:crypto';
import { z } from 'zod/v4';
import { batchItems, batchOutputShape, BatchRefusedError, type BatchOutcome } from '../batch.js';
import { encodePathParam } from '../path-params.js';
import { classifyDaxError, daxErrorSentence, PowerbiHttpError, type DaxErrorClass } from '../errors.js';
import { daxCheckSkipped } from './policy.js';
import { FabricOperationError, FabricOperationPendingError, FabricOperationUnconfirmedError, type UpstreamClient } from './client.js';
import { asObject, datasetPath } from './resources.js';

/**
 * A semantic model's definition, read and changed through the Fabric REST API
 * (https://learn.microsoft.com/en-us/rest/api/fabric/semanticmodel/items/get-semantic-model-definition and
 * .../update-semantic-model-definition), in TMSL form (model.bim, a JSON document).
 *
 * Changing a model works on the whole definition: it is read, the requested changes are made in memory, and the whole
 * definition is written back in one request. So a batch of changes is carried out together or not at all. Before
 * anything is written:
 *
 * - every change is checked against the model (the table, measure or column exists, a new name is free, a delete
 *   leaves nothing that refers to the object);
 * - every new or changed DAX expression of a measure or calculated column is run as a DAX query against the model
 *   (DEFINE MEASURE / DEFINE COLUMN), so Power BI itself checks it;
 * - what the server never changes is compared before and after: security roles and their members, data sources,
 *   Power Query expressions and parameters, partitions and their queries, the data columns, perspectives, and every
 *   model property except the ones a change below needs. Any difference stops the write.
 *
 * Data is never purged (allowPurgeData is never set), and the item's own metadata (.platform) is never sent.
 */

export const MAX_MODEL_CHANGES = 50;
export const MAX_EXPRESSION_LENGTH = 20_000;

type Raw = Record<string, unknown>;

const nameSchema = z
  .string()
  .trim()
  .min(1)
  .max(128)
  .refine(value => !/[\u0000-\u001f\u007f]/.test(value), 'must not contain control characters');

const expressionSchema = z.string().trim().min(1).max(MAX_EXPRESSION_LENGTH);
const optionalText = (max: number, what: string) => z.string().max(max).optional().describe(what);

const formatString = optionalText(200, 'Format string, e.g. "#,##0.00", "0.0 %" or "dd-mm-yyyy". Empty text removes it.');
const displayFolder = optionalText(500, 'Display folder; use \\ for a subfolder, e.g. "Sales\\Margins". Empty text removes it.');
const description = optionalText(4000, 'Description shown to report authors. Empty text removes it.');
const isHidden = z.boolean().optional().describe('Hide the object from report authors.');
const dataTypeSchema = z.enum(['string', 'int64', 'double', 'decimal', 'dateTime', 'boolean']);
const summarizeBySchema = z.enum(['default', 'none', 'sum', 'min', 'max', 'count', 'average', 'distinctCount']);
const cultureSchema = z.string().regex(/^[a-z]{2,3}(?:-[A-Za-z0-9]{2,8}){0,2}$/, 'must be a culture name such as "da-DK"');

const relationshipRef = {
  fromTable: nameSchema.describe('The table on the many side, e.g. "Sales".'),
  fromColumn: nameSchema.describe('Its column, e.g. "CustomerKey".'),
  toTable: nameSchema.describe('The table on the one side, e.g. "Customer".'),
  toColumn: nameSchema.describe('Its column, e.g. "CustomerKey".'),
};
const crossFilter = z.enum(['oneDirection', 'bothDirections']).optional().describe('Filter direction (default oneDirection).');

export const modelChangeSchema = z.discriminatedUnion('action', [
  z.strictObject({
    action: z.literal('create_measure'),
    table: nameSchema.describe('The table the measure belongs to.'),
    name: nameSchema,
    expression: expressionSchema.describe('The DAX expression, e.g. DIVIDE([Gross Profit], [Revenue]).'),
    formatString,
    displayFolder,
    description,
    isHidden,
  }),
  z.strictObject({
    action: z.literal('update_measure'),
    table: nameSchema,
    name: nameSchema.describe('The measure as it is named now.'),
    newName: nameSchema.optional().describe('Rename it. References in other measures, calculated columns and calculation items are updated; report visuals that use the old name must be updated in the report.'),
    moveToTable: nameSchema.optional().describe('Move it to another table.'),
    expression: expressionSchema.optional(),
    formatString,
    displayFolder,
    description,
    isHidden,
  }),
  z.strictObject({ action: z.literal('delete_measure'), table: nameSchema, name: nameSchema }),
  z.strictObject({
    action: z.literal('create_calculated_column'),
    table: nameSchema,
    name: nameSchema,
    expression: expressionSchema.describe('The DAX expression, computed per row, e.g. Sales[Quantity] * Sales[Unit Price].'),
    dataType: dataTypeSchema.optional().describe('Data type; Power BI infers it when left out.'),
    formatString,
    displayFolder,
    description,
    isHidden,
    summarizeBy: summarizeBySchema.optional(),
  }),
  z.strictObject({
    action: z.literal('update_column'),
    table: nameSchema,
    name: nameSchema.describe('The column as it is named now (a data column or a calculated column).'),
    newName: nameSchema.optional().describe('Rename it. References in measures, calculated columns, relationships, hierarchies and sorting are updated.'),
    expression: expressionSchema.optional().describe('A new DAX expression; calculated columns only.'),
    formatString,
    displayFolder,
    description,
    isHidden,
    summarizeBy: summarizeBySchema.optional(),
    dataCategory: z.string().max(100).optional().describe('E.g. "City", "Country", "PostalCode", "WebUrl", "ImageUrl". Empty text removes it.'),
    sortByColumn: nameSchema.optional().describe('Sort this column by another column of the same table.'),
  }),
  z.strictObject({ action: z.literal('delete_calculated_column'), table: nameSchema, name: nameSchema }),
  z.strictObject({
    action: z.literal('update_table'),
    table: nameSchema,
    description,
    isHidden,
  }),
  z.strictObject({
    action: z.literal('create_relationship'),
    ...relationshipRef,
    crossFilteringBehavior: crossFilter,
    isActive: z.boolean().optional().describe('Default true.'),
    fromCardinality: z.enum(['many', 'one']).optional().describe('Default many.'),
    toCardinality: z.enum(['many', 'one']).optional().describe('Default one.'),
  }),
  z.strictObject({
    action: z.literal('update_relationship'),
    ...relationshipRef,
    crossFilteringBehavior: crossFilter,
    isActive: z.boolean().optional(),
  }),
  z.strictObject({ action: z.literal('delete_relationship'), ...relationshipRef }),
  z.strictObject({
    action: z.literal('create_hierarchy'),
    table: nameSchema,
    name: nameSchema,
    levels: z
      .array(z.strictObject({ name: nameSchema, column: nameSchema }))
      .min(1)
      .max(10)
      .describe('Top level first, e.g. Year, Quarter, Month.'),
    displayFolder,
    description,
    isHidden,
  }),
  z.strictObject({ action: z.literal('delete_hierarchy'), table: nameSchema, name: nameSchema }),
  z.strictObject({
    action: z.literal('set_translation'),
    culture: cultureSchema.describe('The language, e.g. "da-DK" or "de-DE". Added to the model if it is not there.'),
    objectType: z.enum(['table', 'column', 'measure', 'hierarchy']),
    table: nameSchema,
    name: nameSchema.optional().describe('The column, measure or hierarchy; leave out for the table itself.'),
    caption: optionalText(512, 'The translated name. Empty text removes it.'),
    description: optionalText(4000, 'The translated description. Empty text removes it.'),
    displayFolder: optionalText(500, 'The translated display folder. Empty text removes it.'),
  }),
  z.strictObject({
    action: z.literal('create_calculation_group'),
    name: nameSchema.describe('The calculation group table, e.g. "Time Intelligence".'),
    columnName: nameSchema.optional().describe('Its column of item names (default "Name").'),
    precedence: z.number().int().min(0).max(1000).optional(),
    description,
    items: z
      .array(
        z.strictObject({
          name: nameSchema,
          expression: expressionSchema.describe('DAX with SELECTEDMEASURE(), e.g. CALCULATE(SELECTEDMEASURE(), DATESYTD(\'Date\'[Date])).'),
          formatStringExpression: expressionSchema.optional(),
        }),
      )
      .min(1)
      .max(50),
  }),
  z.strictObject({
    action: z.literal('set_calculation_item'),
    group: nameSchema.describe('The calculation group table.'),
    name: nameSchema.describe('The item; created when it is not there.'),
    expression: expressionSchema,
    formatStringExpression: z.string().max(MAX_EXPRESSION_LENGTH).optional().describe('Empty text removes it.'),
    ordinal: z.number().int().min(0).max(1000).optional(),
  }),
  z.strictObject({ action: z.literal('delete_calculation_item'), group: nameSchema, name: nameSchema }),
]);

export type ModelChange = z.infer<typeof modelChangeSchema>;

export const changeModelInputShape = {
  items: batchItems(modelChangeSchema, MAX_MODEL_CHANGES),
};

export const changeModelOutputShape = {
  ...batchOutputShape(
    z.strictObject({
      action: z.string(),
      object: z.string(),
      before: z
        .record(z.string(), z.union([z.string(), z.number(), z.boolean(), z.null()]))
        .optional()
        .describe('For a row that changed or deleted something: the values it had before (null when it had none), to say what changed or undo it by hand.'),
    }),
  ),
  daxChecked: z.number().int().describe('Measures and calculated columns Power BI checked before the write.'),
  notes: z.array(z.string()).describe('What to do next, e.g. refresh the model for new calculated columns.'),
};

// ---- Reading and writing the definition ----

interface Definition {
  /** Every part as read, except .platform. */
  parts: Array<{ path: string; payload: string; payloadType: string }>;
  model: Raw;
  bim: Raw;
}

function fabricModelPath(workspaceId: string, datasetId: string): string {
  return `/workspaces/${encodePathParam(workspaceId, 'workspaceId')}/semanticModels/${encodePathParam(datasetId, 'datasetId')}`;
}

/** Our own sentence for a failed read or write of a definition, from the status and a known Fabric code. */
export function definitionFailure(error: unknown, writing: boolean): string | undefined {
  const code = error instanceof PowerbiHttpError || error instanceof FabricOperationError ? error.code : undefined;
  const status = error instanceof PowerbiHttpError ? error.status : undefined;
  const reasons: Record<string, string> = {
    OperationNotSupportedForItem:
      'Power BI does not allow reading or changing this semantic model\'s definition. That is the case for a model that is not a regular semantic model (for example a push dataset, a live connection or a model in a workspace whose capacity or license does not support it).',
    CorruptedPayload: 'Power BI did not accept the changed definition. Nothing was changed.',
    InvalidDefinitionParts: 'Power BI did not accept the changed definition. Nothing was changed.',
    InvalidDefinitionFormat: 'Power BI did not accept the changed definition. Nothing was changed.',
    ItemNotFound: 'Power BI found no such semantic model in that workspace.',
    InsufficientPrivileges: 'The person needs Write permission on the semantic model (a workspace Contributor, Member or Admin, or Write on the model).',
    InsufficientScopes: 'The access does not include changing semantic models (delegated permission SemanticModel.ReadWrite.All). Connect again and agree to it.',
    Unauthorized: 'The access does not include changing semantic models (delegated permission SemanticModel.ReadWrite.All). Connect again and agree to it.',
    FeatureNotAvailable: 'Power BI does not offer this for the semantic model\'s workspace: it needs a capacity or license that supports changing model definitions.',
    CapacityNotActive: 'The workspace\'s capacity is paused or not active, so the semantic model cannot be changed now.',
    RequestBlocked: 'Power BI blocked the request (a tenant setting or policy).',
    ItemDefinitionBlockedBySensitivityLabel: 'The semantic model has an encrypted sensitivity label, so its definition cannot be read or changed this way.',
  };
  if (code && reasons[code]) return reasons[code];
  if (status === 401) return 'Power BI did not accept the access for reading or changing model definitions. Connect again and agree to changing semantic models (SemanticModel.ReadWrite.All).';
  if (status === 403) return reasons.InsufficientPrivileges;
  if (status === 404) return reasons.ItemNotFound;
  if (error instanceof FabricOperationError) return writing ? 'Power BI could not apply the changes. Nothing was changed.' : 'Power BI could not read the definition.';
  return undefined;
}

function decode(payload: string): string {
  return Buffer.from(payload, 'base64').toString('utf8');
}

function encode(text: string): string {
  return Buffer.from(text, 'utf8').toString('base64');
}

async function readDefinition(client: UpstreamClient, workspaceId: string, datasetId: string): Promise<Definition> {
  let answer: unknown;
  try {
    answer = await client.fabricOperation(`${fabricModelPath(workspaceId, datasetId)}/getDefinition`, undefined, {
      query: { format: 'TMSL' },
      wantResult: true,
    });
  } catch (error) {
    const reason = definitionFailure(error, false);
    if (reason) throw Object.assign(error as Error, { message: `${reason} ${(error as Error).message}` });
    throw error;
  }
  const definition = asObject(asObject(answer).definition);
  const rawParts = Array.isArray(definition.parts) ? definition.parts.map(asObject) : [];
  const parts = rawParts
    .filter(part => typeof part.path === 'string' && typeof part.payload === 'string' && part.path !== '.platform')
    .map(part => ({ path: part.path as string, payload: part.payload as string, payloadType: String(part.payloadType ?? 'InlineBase64') }));
  const bimPart = parts.find(part => part.path === 'model.bim');
  if (!bimPart) throw new Error('Power BI returned the model definition without model.bim, so it cannot be read here.');
  let bim: Raw;
  try {
    bim = asObject(JSON.parse(decode(bimPart.payload).replace(/^﻿/, '')));
  } catch {
    throw new Error('The model definition Power BI returned could not be read.');
  }
  const model = asObject(bim.model);
  if (!Array.isArray(model.tables)) throw new Error('The model definition Power BI returned has no tables.');
  return { parts, model, bim };
}

// ---- Small helpers on TMSL objects ----

function list(value: unknown): Raw[] {
  return Array.isArray(value) ? (value as unknown[]).filter(item => item && typeof item === 'object').map(item => item as Raw) : [];
}

function str(value: unknown): string | null {
  if (typeof value === 'string') return value;
  if (Array.isArray(value) && value.every(line => typeof line === 'string')) return (value as string[]).join('\n');
  return null;
}

function same(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase();
}

function tables(model: Raw): Raw[] {
  return list(model.tables);
}

function findTable(model: Raw, name: string): Raw | undefined {
  return tables(model).find(table => same(String(table.name), name));
}

function requireTable(model: Raw, name: string): Raw {
  const table = findTable(model, name);
  if (!table) throw new Error(`There is no table "${name}" in the model.`);
  return table;
}

function ensureList(object: Raw, key: string): Raw[] {
  if (!Array.isArray(object[key])) object[key] = [];
  return object[key] as Raw[];
}

function findIn(items: Raw[], name: string): Raw | undefined {
  return items.find(item => same(String(item.name), name));
}

function allMeasures(model: Raw): Array<{ table: Raw; measure: Raw }> {
  return tables(model).flatMap(table => list(table.measures).map(measure => ({ table, measure })));
}

function isCalculated(column: Raw): boolean {
  return column.type === 'calculated';
}

/** Sets a text property, or removes it for empty text; leaves it when undefined. */
function setText(object: Raw, key: string, value: string | undefined): void {
  if (value === undefined) return;
  if (value.trim() === '') delete object[key];
  else object[key] = value;
}

function setFlag(object: Raw, key: string, value: boolean | undefined): void {
  if (value === undefined) return;
  if (value) object[key] = true;
  else delete object[key];
}

function nameInModelIsFree(model: Raw, name: string, except?: Raw): boolean {
  // Measure names are unique in the whole model, and may not be the name of a column in any table.
  return !tables(model).some(
    table =>
      list(table.measures).some(m => m !== except && same(String(m.name), name)) ||
      list(table.columns).some(c => c !== except && same(String(c.name), name)),
  );
}

// ---- References in expressions ----

function escapeBracket(name: string): string {
  return name.replace(/]/g, ']]');
}

function escapeQuote(name: string): string {
  return name.replace(/'/g, "''");
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** `[Name]` as a whole bracketed reference (case-insensitive). */
function bracketPattern(name: string): RegExp {
  return new RegExp(`\\[${escapeRegExp(escapeBracket(name))}\\]`, 'gi');
}

/** `'Table'[Name]` or `Table[Name]` (case-insensitive). */
function qualifiedPattern(table: string, name: string): RegExp {
  const quoted = `'${escapeRegExp(escapeQuote(table))}'`;
  const bare = /^[A-Za-z_][A-Za-z0-9_]*$/.test(table) ? `|(?<![A-Za-z0-9_'])${escapeRegExp(table)}` : '';
  return new RegExp(`(?:${quoted}${bare})\\s*\\[${escapeRegExp(escapeBracket(name))}\\]`, 'gi');
}

/**
 * `[Name]` without a table in front of it (a column named in a row context, or a measure), as a matcher. A reference
 * counts as qualified only after a quoted name or after a bare word that is a table of the model, so `RETURN [Name]`
 * or `NOT [Name]` is unqualified.
 */
function unqualifiedPattern(name: string, model: Raw): { test: (text: string) => boolean; replace: (text: string, replacement: string) => string } {
  const tableNames = new Set(tables(model).map(t => String(t.name).toLowerCase()));
  const pattern = new RegExp(`\\[${escapeRegExp(escapeBracket(name))}\\]`, 'gi');
  const isBare = (text: string, at: number) => {
    const before = text.slice(0, at).replace(/\s+$/, '');
    if (before.endsWith("'")) return false;
    const word = /([A-Za-z_][A-Za-z0-9_]*)$/.exec(before)?.[1];
    return !(word && tableNames.has(word.toLowerCase()));
  };
  return {
    test: text => [...text.matchAll(pattern)].some(m => isBare(text, m.index ?? 0)),
    replace: (text, replacement) => text.replace(pattern, (match, offset: number) => (isBare(text, offset) ? replacement : match)),
  };
}
function matches(pattern: RegExp, text: string): boolean {
  pattern.lastIndex = 0;
  return pattern.test(text);
}

/** True when a security role filters rows: then relationships decide what its filter reaches. */
function hasRowLevelSecurity(model: Raw): boolean {
  return list(model.roles).some(role => list(role.tablePermissions).some(p => (str(p.filterExpression) ?? '').trim() !== ''));
}

/** The security role that protects a column (column-level security), or undefined. */
function columnSecuredBy(model: Raw, table: string, column: string): string | undefined {
  for (const role of list(model.roles)) {
    for (const permission of list(role.tablePermissions)) {
      if (same(String(permission.name), table) && list(permission.columnPermissions).some(c => same(String(c.name), column))) return String(role.name);
    }
  }
  return undefined;
}

// ---- Row-level security: what a role filter depends on, and what it reaches ----

/** DAX text without string literals and comments, so names inside them are not taken for references. */
function daxCode(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; ) {
    const two = text.slice(i, i + 2);
    if (text[i] === '"') {
      // A string; "" inside it is a quote.
      i += 1;
      while (i < text.length && !(text[i] === '"' && text[i + 1] !== '"')) i += text[i] === '"' ? 2 : 1;
      i += 1;
      out += '""';
    } else if (two === '//' || two === '--') {
      while (i < text.length && text[i] !== '\n') i += 1;
    } else if (two === '/*') {
      const end = text.indexOf('*/', i + 2);
      i = end < 0 ? text.length : end + 2;
      out += ' ';
    } else if (text[i] === "'") {
      // A quoted table name; '' inside it is a quote.
      let j = i + 1;
      while (j < text.length && !(text[j] === "'" && text[j + 1] !== "'")) j += text[j] === "'" ? 2 : 1;
      out += text.slice(i, j + 1);
      i = j + 1;
    } else if (text[i] === '[') {
      let j = i + 1;
      while (j < text.length && !(text[j] === ']' && text[j + 1] !== ']')) j += text[j] === ']' ? 2 : 1;
      out += text.slice(i, j + 1);
      i = j + 1;
    } else {
      out += text[i];
      i += 1;
    }
  }
  return out;
}

interface DaxReferences {
  /** Tables named in the expression, lower case: as a table argument or in front of a column. */
  tables: Set<string>;
  /** Tables named as a whole, as a table argument, lower case. */
  whole: Set<string>;
  /** `Table[Name]` references, both lower case. */
  qualified: Array<{ table: string; name: string }>;
  /** `[Name]` without a table, lower case. */
  bare: Set<string>;
  /** Functions called, upper case. */
  functions: Set<string>;
}

function daxReferences(text: string, model: Raw): DaxReferences {
  const code = daxCode(text);
  const tableNames = new Set(tables(model).map(t => String(t.name).toLowerCase()));
  const out: DaxReferences = { tables: new Set(), whole: new Set(), qualified: [], bare: new Set(), functions: new Set() };
  // Unquoted names may hold letters of any script.
  const token = /'((?:[^']|'')*)'|\[((?:[^\]]|\]\])*)\]|([\p{L}_][\p{L}\p{N}_.]*)/gu;
  let pendingTable: string | undefined;
  for (const match of code.matchAll(token)) {
    const after = code.slice((match.index ?? 0) + match[0].length);
    if (match[1] !== undefined) {
      const name = match[1].replace(/''/g, "'").toLowerCase();
      out.tables.add(name);
      pendingTable = /^\s*\[/.test(after) ? name : undefined;
      if (pendingTable === undefined) out.whole.add(name);
    } else if (match[2] !== undefined) {
      const name = match[2].replace(/]]/g, ']').toLowerCase();
      if (pendingTable !== undefined) out.qualified.push({ table: pendingTable, name });
      else out.bare.add(name);
      pendingTable = undefined;
    } else {
      const word = match[3]!;
      pendingTable = undefined;
      if (/^\s*\(/.test(after)) out.functions.add(word.toUpperCase());
      else if (tableNames.has(word.toLowerCase())) {
        out.tables.add(word.toLowerCase());
        if (/^\s*\[/.test(after)) pendingTable = word.toLowerCase();
        else out.whole.add(word.toLowerCase());
      }
    }
  }
  return out;
}

/** Tables a role's row filter reaches: the filtered tables, and the tables their filters flow to through relationships. */
function rowSecuredTables(model: Raw): Set<string> {
  const reached = new Set<string>();
  for (const role of list(model.roles)) {
    for (const permission of list(role.tablePermissions)) {
      if ((str(permission.filterExpression) ?? '').trim() !== '') reached.add(String(permission.name).toLowerCase());
    }
  }
  // A filter flows from the one side to the many side, and back when a relationship filters both ways. Inactive
  // relationships count too: an expression may turn one on.
  let grew = reached.size > 0;
  while (grew) {
    grew = false;
    for (const r of list(model.relationships)) {
      const from = String(r.fromTable).toLowerCase();
      const to = String(r.toTable).toLowerCase();
      const both = r.crossFilteringBehavior === 'bothDirections' || r.securityFilteringBehavior === 'bothDirections' || r.fromCardinality === 'one' || r.toCardinality === 'many';
      if (reached.has(to) && !reached.has(from)) {
        reached.add(from);
        grew = true;
      }
      if (both && reached.has(from) && !reached.has(to)) {
        reached.add(to);
        grew = true;
      }
    }
  }
  return reached;
}

/** Columns a role hides (column-level security), as `table\u0000column` in lower case, and tables a role hides. */
function objectSecured(model: Raw): { columns: Set<string>; tables: Set<string> } {
  const columns = new Set<string>();
  const hiddenTables = new Set<string>();
  for (const role of list(model.roles)) {
    for (const permission of list(role.tablePermissions)) {
      const table = String(permission.name).toLowerCase();
      if (permission.metadataPermission === 'none') hiddenTables.add(table);
      // Only an explicit "read" leaves a listed column visible; anything else counts as hidden.
      for (const column of list(permission.columnPermissions)) {
        if (column.metadataPermission !== 'read') columns.add(`${table}\u0000${String(column.name).toLowerCase()}`);
      }
    }
  }
  return { columns, tables: hiddenTables };
}

interface Reach {
  tables: Set<string>;
  columns: Set<string>;
  measures: Set<Raw>;
  calculatedColumns: Set<Raw>;
  calculationItems: Set<Raw>;
}

function emptyReach(): Reach {
  return { tables: new Set(), columns: new Set(), measures: new Set(), calculatedColumns: new Set(), calculationItems: new Set() };
}

/**
 * Everything an expression depends on, following the measures, calculated columns and calculation items it names into
 * their own expressions. `home` is the table a calculated column belongs to. `[Name]` without a table may be a
 * measure, a column of `home`, or (in an iterator) a column of any table the expression names: all of them count.
 * A whole table named as an argument counts with all its columns.
 */
function expressionReach(model: Raw, text: string, home: Raw | undefined, reach: Reach = emptyReach()): Reach {
  const refs = daxReferences(text, model);
  const visitColumn = (table: Raw, column: Raw) => {
    reach.tables.add(String(table.name).toLowerCase());
    reach.columns.add(`${String(table.name).toLowerCase()}\u0000${String(column.name).toLowerCase()}`);
    if (isCalculated(column) && !reach.calculatedColumns.has(column)) {
      reach.calculatedColumns.add(column);
      expressionReach(model, str(column.expression) ?? '', table, reach);
    }
  };
  const visitMeasure = (measure: Raw) => {
    if (reach.measures.has(measure)) return;
    reach.measures.add(measure);
    for (const text of [measure.expression, asObject(measure.formatStringDefinition).expression, asObject(measure.detailRowsDefinition).expression]) {
      const dax = str(text);
      if (dax) expressionReach(model, dax, undefined, reach);
    }
  };
  const visitTable = (table: Raw) => {
    reach.tables.add(String(table.name).toLowerCase());
    // A calculation group applies its items to the measures it is filtered with.
    for (const item of list(asObject(table.calculationGroup).calculationItems)) {
      if (reach.calculationItems.has(item)) continue;
      reach.calculationItems.add(item);
      for (const text of [item.expression, asObject(item.formatStringDefinition).expression]) {
        const dax = str(text);
        if (dax) expressionReach(model, dax, undefined, reach);
      }
    }
  };
  const named = [...refs.tables].map(name => findTable(model, name)).filter((t): t is Raw => t !== undefined);
  for (const name of refs.tables) reach.tables.add(name);
  for (const table of named) visitTable(table);
  for (const name of refs.whole) {
    const table = findTable(model, name);
    if (table) for (const column of list(table.columns)) visitColumn(table, column);
  }
  for (const { table: tableName, name } of refs.qualified) {
    const table = findTable(model, tableName);
    if (!table) continue;
    const column = findIn(list(table.columns), name);
    if (column) visitColumn(table, column);
    const measure = findIn(list(table.measures), name);
    if (measure) visitMeasure(measure);
  }
  for (const name of refs.bare) {
    for (const { measure } of allMeasures(model).filter(m => same(String(m.measure.name), name))) visitMeasure(measure);
    for (const table of home ? [home, ...named] : named) {
      const column = findIn(list(table.columns), name);
      if (column) visitColumn(table, column);
    }
  }
  return reach;
}

/** The measures, calculated columns and calculation items the row filters of the security roles depend on. */
function rowFilterDependencies(model: Raw): Set<Raw> {
  const reach = emptyReach();
  for (const role of list(model.roles)) {
    for (const permission of list(role.tablePermissions)) {
      const text = str(permission.filterExpression);
      if (text && text.trim() !== '') expressionReach(model, text, findTable(model, String(permission.name)), reach);
    }
  }
  return new Set([...reach.measures, ...reach.calculatedColumns, ...reach.calculationItems]);
}

/**
 * Scalar functions that work on the current row only. A calculated column in a table a row filter reaches may use
 * these and its own columns: then it shows nothing its row does not already show.
 */
const ROW_FUNCTIONS = new Set(
  (
    'IF SWITCH AND OR NOT TRUE FALSE BLANK ISBLANK ISERROR IFERROR COALESCE DIVIDE ROUND ROUNDUP ROUNDDOWN MROUND INT TRUNC ' +
    'ABS SIGN MOD QUOTIENT POWER SQRT EXP LN LOG LOG10 CEILING FLOOR ISEVEN ISODD CURRENCY FIXED FORMAT VALUE CONVERT LEFT ' +
    'RIGHT MID LEN UPPER LOWER TRIM CONCATENATE COMBINEVALUES SUBSTITUTE REPLACE SEARCH FIND EXACT CONTAINSSTRING ' +
    'CONTAINSSTRINGEXACT UNICHAR UNICODE REPT ISNUMBER ISTEXT ISNONTEXT ISLOGICAL DATE TIME DATEVALUE TIMEVALUE YEAR MONTH ' +
    'DAY HOUR MINUTE SECOND WEEKDAY WEEKNUM ISOWEEKNUM QUARTER EOMONTH EDATE DATEDIFF YEARFRAC NETWORKDAYS TODAY NOW ' +
    'UTCTODAY UTCNOW RELATED'
  ).split(' '),
);

/**
 * Tables a calculated column of `home` may reach with RELATED and still stay in its own row: the one side of an active
 * many-to-one relationship from it. A row filter on that table flows to `home`, so the related row is one the person
 * may see whenever they see the row of `home`.
 */
function relatedTables(model: Raw, home: Raw): Set<string> {
  const out = new Set<string>();
  for (const r of list(model.relationships)) {
    if (r.isActive === false || r.fromCardinality === 'one' || r.toCardinality === 'many') continue;
    if (same(String(r.fromTable), String(home.name))) out.add(String(r.toTable).toLowerCase());
  }
  return out;
}

/** What a security role keeps from someone that a reach touches, as a phrase, or undefined. */
function securedIn(model: Raw, reach: Reach, securedTables: ReadonlySet<string>): string | undefined {
  const objects = objectSecured(model);
  if ([...reach.columns].some(c => objects.columns.has(c))) return 'a column that column-level security hides';
  if ([...reach.tables].some(t => objects.tables.has(t))) return 'a table a security role hides';
  if ([...reach.tables].some(t => securedTables.has(t))) return 'a table that row-level security filters';
  return undefined;
}

/**
 * Why a calculated column could show rows or columns a security role keeps from someone, or undefined. A calculated
 * column is computed at refresh, without row-level security, and its values are then visible to everyone who sees its
 * row. So, in a model with security roles, it may read a table a row filter reaches only when it stays in its own
 * row: columns of its own table (and RELATED to a table its rows belong to) and row functions only. It never copies a
 * column column-level security hides, or a table a role hides.
 */
function calculatedColumnLeak(model: Raw, table: Raw, expression: string, securedTables: ReadonlySet<string>): string | undefined {
  const objects = objectSecured(model);
  if (securedTables.size === 0 && objects.columns.size === 0 && objects.tables.size === 0) return undefined;
  const reach = expressionReach(model, expression, table);
  // The column is evaluated over its own table, named or not.
  reach.tables.add(String(table.name).toLowerCase());
  const what = securedIn(model, reach, securedTables);
  if (!what) return undefined;
  const tableName = String(table.name).toLowerCase();
  const refs = daxReferences(expression, model);
  const related = refs.functions.has('RELATED') ? relatedTables(model, table) : new Set<string>();
  const ownRow =
    what === 'a table that row-level security filters' &&
    reach.measures.size === 0 &&
    reach.calculationItems.size === 0 &&
    refs.whole.size === 0 &&
    [...reach.tables].every(t => t === tableName || related.has(t)) &&
    [...refs.functions].every(f => ROW_FUNCTIONS.has(f)) &&
    [...refs.bare].every(name => findIn(list(table.columns), name));
  if (ownRow) return undefined;
  return `The calculated column reads ${what}. A calculated column is computed without row-level security, so it could show rows or values a role keeps from someone; this server only adds or changes one there when it uses nothing but its own row (columns of its own table, RELATED, and row functions such as IF, DIVIDE or FORMAT). Change it in Power BI Desktop.`;
}

/** Calculated tables of the model with their DAX: computed at refresh without row-level security, like columns. */
function calculatedTables(model: Raw): Array<{ table: Raw; expression: string }> {
  const out: Array<{ table: Raw; expression: string }> = [];
  for (const table of tables(model)) {
    for (const partition of list(table.partitions)) {
      const source = asObject(partition.source);
      const expression = str(source.expression);
      if (source.type === 'calculated' && expression) out.push({ table, expression });
    }
  }
  return out;
}

/**
 * Rows that would make a calculated column or table already in the model read what a security role keeps from
 * someone: by changing a measure, calculated column or calculation item it uses, or a relationship that makes a table
 * it reads filtered. Each such row gets a reason.
 */
function indirectLeaks(model: Raw, changed: Map<Raw, number>, relationshipRows: number[], securedBefore: ReadonlySet<string>, secured: ReadonlySet<string>, own: ReadonlySet<Raw>): Array<{ index: number; reason: string }> {
  const problems: Array<{ index: number; reason: string }> = [];
  const newlySecured = [...secured].filter(t => !securedBefore.has(t));
  const users: Array<{ label: string; reach: Reach; leak: () => string | undefined }> = [];
  for (const table of tables(model)) {
    for (const column of list(table.columns)) {
      if (!isCalculated(column) || own.has(column)) continue;
      const expression = str(column.expression) ?? '';
      users.push({ label: `the calculated column '${String(table.name)}'[${String(column.name)}]`, reach: expressionReach(model, expression, table), leak: () => calculatedColumnLeak(model, table, expression, secured) });
    }
  }
  for (const { table, expression } of calculatedTables(model)) {
    const reach = expressionReach(model, expression, undefined);
    users.push({ label: `the calculated table "${String(table.name)}"`, reach, leak: () => securedIn(model, reach, secured) });
  }
  for (const user of users) {
    const uses = [...user.reach.measures, ...user.reach.calculatedColumns, ...user.reach.calculationItems].filter(o => changed.has(o)).map(o => changed.get(o)!);
    const viaRelationship = relationshipRows.length > 0 && [...user.reach.tables].some(t => newlySecured.includes(t));
    if (uses.length === 0 && !viaRelationship) continue;
    if (!user.leak()) continue;
    const reason = `With this change, ${user.label} would read what a security role keeps from someone. It is computed without row-level security, so this server does not make that change; change it in Power BI Desktop.`;
    for (const index of new Set([...uses, ...(viaRelationship ? relationshipRows : [])])) problems.push({ index, reason });
  }
  return problems;
}

/** Every DAX expression in the model with a label, editable or not. */
function allExpressions(model: Raw, except?: Raw): Array<{ text: string; label: string }> {
  return [
    ...editableExpressions(model)
      .filter(e => except === undefined || (e.owner !== except && e.owner !== except.formatStringDefinition))
      .map(e => ({ text: str(e.owner[e.key]) ?? '', label: e.label })),
    ...protectedExpressions(model),
  ];
}

/** Every DAX expression the server may rewrite: measures, calculated columns, calculation items and their formats. */
function editableExpressions(model: Raw): Array<{ owner: Raw; key: string; label: string }> {
  const out: Array<{ owner: Raw; key: string; label: string }> = [];
  for (const table of tables(model)) {
    for (const measure of list(table.measures)) {
      out.push({ owner: measure, key: 'expression', label: `measure [${String(measure.name)}]` });
      const fsd = asObject(measure.formatStringDefinition);
      if (measure.formatStringDefinition) out.push({ owner: fsd, key: 'expression', label: `format of [${String(measure.name)}]` });
    }
    for (const column of list(table.columns)) {
      if (isCalculated(column)) out.push({ owner: column, key: 'expression', label: `column '${String(table.name)}'[${String(column.name)}]` });
    }
    for (const item of list(asObject(table.calculationGroup).calculationItems)) {
      out.push({ owner: item, key: 'expression', label: `calculation item ${String(item.name)}` });
      if (item.formatStringDefinition) out.push({ owner: asObject(item.formatStringDefinition), key: 'expression', label: `format of calculation item ${String(item.name)}` });
    }
  }
  return out;
}

/** Expressions the server never rewrites: row-level security filters, calculated tables, KPIs, detail rows. */
function protectedExpressions(model: Raw): Array<{ text: string; label: string }> {
  const out: Array<{ text: string; label: string }> = [];
  for (const role of list(model.roles)) {
    for (const permission of list(role.tablePermissions)) {
      const text = str(permission.filterExpression);
      if (text) out.push({ text, label: `the row-level security role "${String(role.name)}"` });
    }
  }
  for (const table of tables(model)) {
    for (const partition of list(table.partitions)) {
      const source = asObject(partition.source);
      if (source.type === 'calculated') {
        const text = str(source.expression);
        if (text) out.push({ text, label: `the calculated table "${String(table.name)}"` });
      }
    }
    for (const measure of list(table.measures)) {
      const kpi = asObject(measure.kpi);
      for (const key of ['targetExpression', 'statusExpression', 'trendExpression']) {
        const text = str(kpi[key]);
        if (text) out.push({ text, label: `the KPI of [${String(measure.name)}]` });
      }
      const detail = str(asObject(measure.detailRowsDefinition).expression);
      if (detail) out.push({ text: detail, label: `the detail rows of [${String(measure.name)}]` });
    }
  }
  return out;
}

function usedInPerspective(model: Raw, table: string, kind: 'measures' | 'columns' | 'hierarchies', name: string): string | undefined {
  for (const perspective of list(model.perspectives)) {
    for (const pt of list(perspective.tables)) {
      if (same(String(pt.name), table) && list(pt[kind]).some(item => same(String(item.name), name))) return String(perspective.name);
    }
  }
  return undefined;
}

// ---- What is never changed ----

/** Model properties a change may set; every other property is compared before and after. */
const EDITABLE_MODEL_KEYS = new Set(['tables', 'relationships', 'cultures', 'discourageImplicitMeasures']);
/** Table properties a change may set; every other property (partitions above all) is compared. */
const EDITABLE_TABLE_KEYS = new Set(['measures', 'columns', 'hierarchies', 'description', 'isHidden', 'calculationGroup']);

function canonical(value: unknown): string {
  if (value === null || typeof value !== 'object') return JSON.stringify(value ?? null);
  if (Array.isArray(value)) return `[${value.map(canonical).join(',')}]`;
  const entries = Object.entries(value as Raw)
    .filter(([, v]) => v !== undefined)
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
  return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${canonical(v)}`).join(',')}}`;
}

/**
 * The parts of a model this server never changes, in a form to compare: every model property but the editable ones
 * (security roles, data sources, expressions and parameters, perspectives, the model's settings), and per table every
 * property but the editable ones (its partitions and their queries) and its data columns by source column. A table
 * created in this call (a calculation group) is left out by name.
 */
function protectedView(model: Raw, newTables: ReadonlySet<string>): string {
  const top: Raw = {};
  for (const [key, value] of Object.entries(model)) if (!EDITABLE_MODEL_KEYS.has(key)) top[key] = value;
  const tableViews = tables(model)
    .filter(table => !newTables.has(String(table.name).toLowerCase()))
    .map(table => {
      const view: Raw = {};
      for (const [key, value] of Object.entries(table)) if (!EDITABLE_TABLE_KEYS.has(key)) view[key] = value;
      view.dataColumns = list(table.columns)
        .filter(column => !isCalculated(column))
        .map(column => ({ sourceColumn: column.sourceColumn ?? null, dataType: column.dataType ?? null, type: column.type ?? null }))
        .sort((a, b) => canonical(a).localeCompare(canonical(b)));
      return view;
    })
    .sort((a, b) => String(a.name).localeCompare(String(b.name)));
  return canonical({ top, tables: tableViews });
}

// ---- Applying changes ----

interface Applied {
  action: string;
  object: string;
  /** What the row changed or deleted, as it was before: so the caller can say what changed and undo it by hand. */
  before?: Record<string, string | number | boolean | null>;
}

type Scalar = string | number | boolean | null;

function scalar(value: unknown): Scalar {
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value;
  return str(value);
}

/** The values of `keys` on an object, as they are now (an absent value as null). */
function valuesOf(object: Raw, keys: readonly string[]): Record<string, Scalar> {
  return Object.fromEntries(keys.map(key => [key, scalar(object[key])]));
}

const OBJECT_KEYS = ['expression', 'formatString', 'displayFolder', 'description', 'isHidden'] as const;

/**
 * The object a row changes or deletes, and its values before the row: for an update the fields the row gives, for a
 * delete the whole object. Undefined for a row that makes something new (set_calculation_item on a new item gives
 * `expression: null`, so it reads the same as an update) or names something that is not there (the row itself then
 * says so). Read before the row is applied.
 */
function beforeValues(model: Raw, change: ModelChange): Record<string, Scalar> | undefined {
  /** The fields an update row gives, as the object's own keys. */
  const given = (keys: readonly string[]) => keys.filter(key => (change as Record<string, unknown>)[key] !== undefined);
  switch (change.action) {
    case 'update_measure':
    case 'delete_measure': {
      const table = findTable(model, change.table);
      const measure = table ? findIn(list(table.measures), change.name) : undefined;
      if (!table || !measure) return undefined;
      if (change.action === 'delete_measure') return { table: String(table.name), name: String(measure.name), ...valuesOf(measure, OBJECT_KEYS), formatStringExpression: scalar(asObject(measure.formatStringDefinition).expression) };
      return {
        ...(change.newName !== undefined ? { name: String(measure.name) } : {}),
        ...(change.moveToTable !== undefined ? { table: String(table.name) } : {}),
        ...valuesOf(measure, given(OBJECT_KEYS)),
      };
    }
    case 'update_column':
    case 'delete_calculated_column': {
      const table = findTable(model, change.table);
      const column = table ? findIn(list(table.columns), change.name) : undefined;
      if (!table || !column) return undefined;
      if (change.action === 'delete_calculated_column') return { table: String(table.name), name: String(column.name), dataType: scalar(column.dataType), ...valuesOf(column, [...OBJECT_KEYS, 'summarizeBy', 'dataCategory', 'sortByColumn']) };
      return {
        ...(change.newName !== undefined ? { name: String(column.name) } : {}),
        ...valuesOf(column, given([...OBJECT_KEYS, 'summarizeBy', 'dataCategory', 'sortByColumn'])),
      };
    }
    case 'update_table': {
      const table = findTable(model, change.table);
      return table ? valuesOf(table, given(['description', 'isHidden'])) : undefined;
    }
    case 'update_relationship':
    case 'delete_relationship': {
      const relationship = findRelationship(model, change);
      if (!relationship) return undefined;
      const all = {
        crossFilteringBehavior: typeof relationship.crossFilteringBehavior === 'string' ? relationship.crossFilteringBehavior : 'oneDirection',
        isActive: relationship.isActive !== false,
      };
      if (change.action === 'update_relationship') return Object.fromEntries(Object.entries(all).filter(([key]) => (change as Record<string, unknown>)[key] !== undefined));
      return {
        ...all,
        fromCardinality: typeof relationship.fromCardinality === 'string' ? relationship.fromCardinality : 'many',
        toCardinality: typeof relationship.toCardinality === 'string' ? relationship.toCardinality : 'one',
      };
    }
    case 'delete_hierarchy': {
      const table = findTable(model, change.table);
      const hierarchy = table ? findIn(list(table.hierarchies), change.name) : undefined;
      if (!hierarchy) return undefined;
      return { table: String(table!.name), name: String(hierarchy.name), levels: list(hierarchy.levels).map(l => `${String(l.name)}: ${String(l.column)}`).join('; '), ...valuesOf(hierarchy, ['displayFolder', 'description', 'isHidden']) };
    }
    case 'set_calculation_item':
    case 'delete_calculation_item': {
      const group = findTable(model, change.group);
      const item = group ? findIn(list(asObject(group.calculationGroup).calculationItems), change.name) : undefined;
      if (!item) return change.action === 'set_calculation_item' ? { expression: null } : undefined;
      return { expression: scalar(item.expression), formatStringExpression: scalar(asObject(item.formatStringDefinition).expression), ordinal: scalar(item.ordinal) };
    }
    case 'set_translation': {
      const culture = list(model.cultures).find(c => String(c.name).toLowerCase() === change.culture.toLowerCase());
      const table = culture ? cultureTable(model, culture, change.table, false) : undefined;
      const kind = change.objectType === 'column' ? 'columns' : change.objectType === 'measure' ? 'measures' : 'hierarchies';
      const entry = table && change.objectType !== 'table' ? findIn(list(table[kind]), change.name ?? '') : table;
      return {
        caption: entry ? scalar(entry.translatedCaption) : null,
        description: entry ? scalar(entry.translatedDescription) : null,
        ...(change.objectType !== 'table' ? { displayFolder: entry ? scalar(entry.translatedDisplayFolder) : null } : {}),
      };
    }
    default:
      return undefined;
  }
}

interface DaxCheck {
  kind: 'measure' | 'column';
  table: string;
  name: string;
  expression: string;
  /** For a column that already exists: the name it is checked under. */
  checkName?: string;
  index: number;
}

interface ChangeState {
  model: Raw;
  checks: DaxCheck[];
  newTables: Set<string>;
  notes: Set<string>;
  /** New names given in this call: Power BI does not know them yet, so a DAX check cannot use them. */
  renamed: string[];
  /** Measures and calculated columns a role's row filter depends on: their expressions are never changed. */
  rowFilterDependencies: Set<Raw>;
  /** Calculated columns made or given a new expression in this call, checked against security when all rows are in. */
  calculated: Array<{ table: Raw; column: Raw; index: number }>;
  /** Measures, calculated columns and calculation items whose DAX this call sets, by the row that sets it last. */
  changed: Map<Raw, number>;
  /** Rows that make or change a relationship. */
  relationshipRows: number[];
}

const ROW_FILTER_DEPENDENCY =
  'A row-level security role depends on it (directly or through other measures and columns), so changing its expression could change what the role lets people see. This server never changes that; change it in Power BI Desktop.';

const REPORT_NAME_NOTE =
  'Report visuals that use a renamed field show an error until the field is chosen again in the report.';
const RECALC_NOTE =
  'New or changed calculated columns and calculation groups get their values at the next refresh of the model: start one with powerbi_refresh_dataset.';

function applyChange(state: ChangeState, change: ModelChange, index: number): Applied {
  const { model } = state;
  switch (change.action) {
    case 'create_measure': {
      const table = requireTable(model, change.table);
      if (!nameInModelIsFree(model, change.name)) throw new Error(`The name "${change.name}" is already used by a measure or column in the model.`);
      const measure: Raw = { name: change.name, expression: change.expression, lineageTag: randomUUID() };
      setText(measure, 'formatString', change.formatString);
      setText(measure, 'displayFolder', change.displayFolder);
      setText(measure, 'description', change.description);
      setFlag(measure, 'isHidden', change.isHidden);
      ensureList(table, 'measures').push(measure);
      state.changed.set(measure, index);
      state.checks.push({ kind: 'measure', table: String(table.name), name: change.name, expression: change.expression, index });
      return { action: change.action, object: `[${change.name}]` };
    }
    case 'update_measure': {
      const table = requireTable(model, change.table);
      const measure = findIn(list(table.measures), change.name);
      if (!measure) throw new Error(`There is no measure "${change.name}" in the table "${change.table}".`);
      const oldName = String(measure.name);
      if (change.newName !== undefined && !same(change.newName, oldName)) {
        if (!nameInModelIsFree(model, change.newName, measure)) throw new Error(`The name "${change.newName}" is already used by a measure or column in the model.`);
        if (tables(model).some(t => list(t.columns).some(c => same(String(c.name), oldName)))) {
          throw new Error(`"${oldName}" is also the name of a column, so references to the measure cannot be told apart: rename it in Power BI Desktop.`);
        }
        const perspective = usedInPerspective(model, String(table.name), 'measures', oldName);
        if (perspective) throw new Error(`The measure is in the perspective "${perspective}", which this server does not change.`);
        const blocked = protectedExpressions(model).find(e => bracketPattern(oldName).test(e.text));
        if (blocked) throw new Error(`The measure is used in ${blocked.label}, which this server never changes.`);
        for (const { owner, key } of editableExpressions(model)) {
          const text = str(owner[key]);
          if (text && bracketPattern(oldName).test(text)) owner[key] = text.replace(bracketPattern(oldName), `[${escapeBracket(change.newName)}]`);
        }
        renameInCultures(model, String(table.name), 'measures', oldName, change.newName);
        measure.name = change.newName;
        state.renamed.push(change.newName);
        state.notes.add(REPORT_NAME_NOTE);
      }
      if (change.expression !== undefined) {
        if (state.rowFilterDependencies.has(measure) && change.expression !== str(measure.expression)) throw new Error(ROW_FILTER_DEPENDENCY);
        measure.expression = change.expression;
        state.changed.set(measure, index);
      }
      setText(measure, 'formatString', change.formatString);
      setText(measure, 'displayFolder', change.displayFolder);
      setText(measure, 'description', change.description);
      setFlag(measure, 'isHidden', change.isHidden);
      let home = table;
      if (change.moveToTable !== undefined && !same(change.moveToTable, String(table.name))) {
        home = requireTable(model, change.moveToTable);
        if (asObject(home).calculationGroup) throw new Error('A measure cannot be moved to a calculation group.');
        const inPerspective = usedInPerspective(model, String(table.name), 'measures', String(measure.name));
        if (inPerspective) throw new Error(`The measure is in the perspective "${inPerspective}", which this server does not change.`);
        const qualified = qualifiedPattern(String(table.name), String(measure.name));
        const user = allExpressions(model).find(e => matches(qualified, e.text));
        if (user) throw new Error(`The measure is named with its table in ${user.label}; change that first.`);
        table.measures = list(table.measures).filter(m => m !== measure);
        ensureList(home, 'measures').push(measure);
        moveInCultures(model, String(table.name), String(home.name), String(measure.name));
      }
      const expression = str(measure.expression);
      if (expression && (change.expression !== undefined || change.newName !== undefined)) {
        state.checks.push({ kind: 'measure', table: String(table.name), name: String(measure.name), expression, index });
      }
      return { action: change.action, object: `[${String(measure.name)}]` };
    }
    case 'delete_measure': {
      const table = requireTable(model, change.table);
      const measure = findIn(list(table.measures), change.name);
      if (!measure) throw new Error(`There is no measure "${change.name}" in the table "${change.table}".`);
      const name = String(measure.name);
      const user = [...editableExpressions(model).filter(e => e.owner !== measure && e.owner !== measure.formatStringDefinition).map(e => ({ text: str(e.owner[e.key]) ?? '', label: e.label })), ...protectedExpressions(model)].find(
        e => bracketPattern(name).test(e.text),
      );
      if (user) throw new Error(`The measure is used in ${user.label}; change that first.`);
      const perspective = usedInPerspective(model, String(table.name), 'measures', name);
      if (perspective) throw new Error(`The measure is in the perspective "${perspective}", which this server does not change.`);
      table.measures = list(table.measures).filter(m => m !== measure);
      removeFromCultures(model, String(table.name), 'measures', name);
      return { action: change.action, object: `[${name}]` };
    }
    case 'create_calculated_column': {
      const table = requireTable(model, change.table);
      if (table.calculationGroup) throw new Error('A calculated column cannot be added to a calculation group.');
      if (findIn(list(table.columns), change.name) || allMeasures(model).some(m => same(String(m.measure.name), change.name))) {
        throw new Error(`The name "${change.name}" is already used in the table or by a measure.`);
      }
      const column: Raw = { type: 'calculated', name: change.name, expression: change.expression, lineageTag: randomUUID() };
      if (change.dataType) column.dataType = change.dataType;
      setText(column, 'formatString', change.formatString);
      setText(column, 'displayFolder', change.displayFolder);
      setText(column, 'description', change.description);
      setFlag(column, 'isHidden', change.isHidden);
      if (change.summarizeBy) column.summarizeBy = change.summarizeBy;
      ensureList(table, 'columns').push(column);
      state.calculated.push({ table, column, index });
      state.checks.push({ kind: 'column', table: String(table.name), name: change.name, expression: change.expression, index });
      state.notes.add(RECALC_NOTE);
      return { action: change.action, object: `'${String(table.name)}'[${change.name}]` };
    }
    case 'update_column': {
      const table = requireTable(model, change.table);
      const column = findIn(list(table.columns), change.name);
      if (!column) throw new Error(`There is no column "${change.name}" in the table "${change.table}".`);
      if (column.type === 'rowNumber') throw new Error('That column is internal to Power BI and cannot be changed.');
      if (change.expression !== undefined) {
        if (!isCalculated(column)) throw new Error('Only a calculated column has a DAX expression; this is a data column.');
        if (state.rowFilterDependencies.has(column) && change.expression !== str(column.expression)) throw new Error(ROW_FILTER_DEPENDENCY);
        column.expression = change.expression;
        state.calculated.push({ table, column, index });
        state.changed.set(column, index);
        state.notes.add(RECALC_NOTE);
      }
      if (change.newName !== undefined && !same(change.newName, String(column.name))) {
        renameColumn(model, table, column, change.newName);
        state.renamed.push(change.newName);
        state.notes.add(REPORT_NAME_NOTE);
      }
      setText(column, 'formatString', change.formatString);
      setText(column, 'displayFolder', change.displayFolder);
      setText(column, 'description', change.description);
      setFlag(column, 'isHidden', change.isHidden);
      if (change.summarizeBy) column.summarizeBy = change.summarizeBy;
      setText(column, 'dataCategory', change.dataCategory);
      if (change.sortByColumn !== undefined) {
        const by = findIn(list(table.columns), change.sortByColumn);
        if (!by) throw new Error(`There is no column "${change.sortByColumn}" in the table "${String(table.name)}" to sort by.`);
        if (by === column) throw new Error('A column cannot be sorted by itself.');
        column.sortByColumn = String(by.name);
      }
      if (isCalculated(column) && (change.expression !== undefined || change.newName !== undefined)) {
        const expression = str(column.expression);
        if (expression) {
          state.checks.push({ kind: 'column', table: String(table.name), name: String(column.name), expression, checkName: `__check_${index}`, index });
        }
      }
      return { action: change.action, object: `'${String(table.name)}'[${String(column.name)}]` };
    }
    case 'delete_calculated_column': {
      const table = requireTable(model, change.table);
      const column = findIn(list(table.columns), change.name);
      if (!column) throw new Error(`There is no column "${change.name}" in the table "${change.table}".`);
      if (!isCalculated(column)) throw new Error('Only a calculated column can be deleted here; this is a data column.');
      const name = String(column.name);
      const blocker = columnUse(model, table, column);
      if (blocker) throw new Error(`The column is used in ${blocker}; change that first.`);
      table.columns = list(table.columns).filter(c => c !== column);
      removeFromCultures(model, String(table.name), 'columns', name);
      return { action: change.action, object: `'${String(table.name)}'[${name}]` };
    }
    case 'update_table': {
      const table = requireTable(model, change.table);
      setText(table, 'description', change.description);
      setFlag(table, 'isHidden', change.isHidden);
      return { action: change.action, object: `'${String(table.name)}'` };
    }
    case 'create_relationship': {
      state.relationshipRows.push(index);
      const from = requireTable(model, change.fromTable);
      const to = requireTable(model, change.toTable);
      const fromColumn = findIn(list(from.columns), change.fromColumn);
      const toColumn = findIn(list(to.columns), change.toColumn);
      if (!fromColumn) throw new Error(`There is no column "${change.fromColumn}" in the table "${change.fromTable}".`);
      if (!toColumn) throw new Error(`There is no column "${change.toColumn}" in the table "${change.toTable}".`);
      if (from === to) throw new Error('A relationship joins two different tables.');
      if (findRelationship(model, change)) throw new Error('That relationship is already in the model.');
      const relationship: Raw = {
        name: randomUUID(),
        fromTable: String(from.name),
        fromColumn: String(fromColumn.name),
        toTable: String(to.name),
        toColumn: String(toColumn.name),
      };
      if (change.crossFilteringBehavior === 'bothDirections') relationship.crossFilteringBehavior = 'bothDirections';
      if (change.isActive === false) relationship.isActive = false;
      if (change.fromCardinality === 'one') relationship.fromCardinality = 'one';
      if (change.toCardinality === 'many') relationship.toCardinality = 'many';
      ensureList(model, 'relationships').push(relationship);
      return { action: change.action, object: relationshipLabel(relationship) };
    }
    case 'update_relationship': {
      state.relationshipRows.push(index);
      const relationship = findRelationship(model, change);
      if (!relationship) throw new Error('There is no such relationship in the model.');
      const narrows = (change.isActive === false && relationship.isActive !== false) || (change.crossFilteringBehavior === 'oneDirection' && relationship.crossFilteringBehavior === 'bothDirections');
      if (narrows && hasRowLevelSecurity(model)) throw new Error(RLS_RELATIONSHIP);
      if (change.isActive === false) relationshipInUse(model, relationship);
      if (change.crossFilteringBehavior === 'bothDirections') relationship.crossFilteringBehavior = 'bothDirections';
      if (change.crossFilteringBehavior === 'oneDirection') delete relationship.crossFilteringBehavior;
      if (change.isActive === true) delete relationship.isActive;
      if (change.isActive === false) relationship.isActive = false;
      return { action: change.action, object: relationshipLabel(relationship) };
    }
    case 'delete_relationship': {
      const relationship = findRelationship(model, change);
      if (!relationship) throw new Error('There is no such relationship in the model.');
      if (hasRowLevelSecurity(model)) throw new Error(RLS_RELATIONSHIP);
      relationshipInUse(model, relationship);
      model.relationships = list(model.relationships).filter(r => r !== relationship);
      return { action: change.action, object: relationshipLabel(relationship) };
    }
    case 'create_hierarchy': {
      const table = requireTable(model, change.table);
      if (findIn(list(table.hierarchies), change.name)) throw new Error(`The table already has a hierarchy "${change.name}".`);
      const levels = change.levels.map((level, ordinal) => {
        const column = findIn(list(table.columns), level.column);
        if (!column) throw new Error(`There is no column "${level.column}" in the table "${String(table.name)}".`);
        return { name: level.name, ordinal, column: String(column.name), lineageTag: randomUUID() };
      });
      const hierarchy: Raw = { name: change.name, levels, lineageTag: randomUUID() };
      setText(hierarchy, 'displayFolder', change.displayFolder);
      setText(hierarchy, 'description', change.description);
      setFlag(hierarchy, 'isHidden', change.isHidden);
      ensureList(table, 'hierarchies').push(hierarchy);
      return { action: change.action, object: `'${String(table.name)}' ${change.name}` };
    }
    case 'delete_hierarchy': {
      const table = requireTable(model, change.table);
      const hierarchy = findIn(list(table.hierarchies), change.name);
      if (!hierarchy) throw new Error(`There is no hierarchy "${change.name}" in the table "${change.table}".`);
      const perspective = usedInPerspective(model, String(table.name), 'hierarchies', String(hierarchy.name));
      if (perspective) throw new Error(`The hierarchy is in the perspective "${perspective}", which this server does not change.`);
      const variation = tables(model).some(t => list(t.columns).some(c => list(c.variations).some(v => { const d = asObject(v.defaultHierarchy); return same(String(d.table ?? ''), String(table.name)) && same(String(d.hierarchy ?? ''), String(hierarchy.name)); })));
      if (variation) throw new Error('The hierarchy is used by a column variation, which this server does not change.');
      table.hierarchies = list(table.hierarchies).filter(h => h !== hierarchy);
      removeFromCultures(model, String(table.name), 'hierarchies', String(hierarchy.name));
      return { action: change.action, object: `'${String(table.name)}' ${String(hierarchy.name)}` };
    }
    case 'set_translation':
      return setTranslation(model, change);
    case 'create_calculation_group': {
      if (findTable(model, change.name)) throw new Error(`There is already a table named "${change.name}".`);
      const columnName = change.columnName ?? 'Name';
      if (same(columnName, 'Ordinal')) throw new Error('The column of a calculation group cannot be named "Ordinal": that is its sort column.');
      const items = change.items.map((item, ordinal) => {
        const out: Raw = { name: item.name, expression: item.expression, ordinal };
        if (item.formatStringExpression) out.formatStringDefinition = { expression: item.formatStringExpression };
        return out;
      });
      const names = new Set(items.map(item => String(item.name).toLowerCase()));
      if (names.size !== items.length) throw new Error('Two calculation items have the same name.');
      const table: Raw = {
        name: change.name,
        lineageTag: randomUUID(),
        calculationGroup: { ...(change.precedence !== undefined ? { precedence: change.precedence } : {}), calculationItems: items },
        columns: [
          { name: columnName, dataType: 'string', sourceColumn: 'Name', sortByColumn: 'Ordinal', lineageTag: randomUUID(), summarizeBy: 'none' },
          { name: 'Ordinal', dataType: 'int64', sourceColumn: 'Ordinal', isHidden: true, lineageTag: randomUUID(), summarizeBy: 'sum' },
        ],
        partitions: [{ name: `${change.name}-${randomUUID()}`, mode: 'import', source: { type: 'calculationGroup' } }],
      };
      setText(table, 'description', change.description);
      ensureList(model, 'tables').push(table);
      state.newTables.add(change.name.toLowerCase());
      if (model.discourageImplicitMeasures !== true) {
        model.discourageImplicitMeasures = true;
        state.notes.add('The model now discourages implicit measures, as calculation groups require: report authors add measures instead of summing columns directly.');
      }
      state.notes.add(RECALC_NOTE);
      return { action: change.action, object: `'${change.name}'` };
    }
    case 'set_calculation_item': {
      const group = requireTable(model, change.group);
      if (!group.calculationGroup) throw new Error(`The table "${change.group}" is not a calculation group.`);
      const calculationGroup = asObject(group.calculationGroup);
      const items = ensureList(calculationGroup, 'calculationItems');
      let item = findIn(items, change.name);
      if (!item) {
        item = { name: change.name, ordinal: items.reduce((max, i) => Math.max(max, typeof i.ordinal === 'number' ? i.ordinal : -1), -1) + 1 };
        items.push(item);
      }
      if (state.rowFilterDependencies.has(item) && (change.expression !== str(item.expression) || change.formatStringExpression !== undefined)) throw new Error(ROW_FILTER_DEPENDENCY);
      item.expression = change.expression;
      state.changed.set(item, index);
      if (change.ordinal !== undefined) item.ordinal = change.ordinal;
      if (change.formatStringExpression !== undefined) {
        if (change.formatStringExpression.trim() === '') delete item.formatStringDefinition;
        else item.formatStringDefinition = { expression: change.formatStringExpression };
      }
      state.notes.add(RECALC_NOTE);
      return { action: change.action, object: `'${String(group.name)}' ${String(item.name)}` };
    }
    case 'delete_calculation_item': {
      const group = requireTable(model, change.group);
      if (!group.calculationGroup) throw new Error(`The table "${change.group}" is not a calculation group.`);
      const calculationGroup = asObject(group.calculationGroup);
      const items = list(calculationGroup.calculationItems);
      const item = findIn(items, change.name);
      if (!item) throw new Error(`There is no calculation item "${change.name}" in "${change.group}".`);
      if (items.length === 1) throw new Error('A calculation group keeps at least one item.');
      if (state.rowFilterDependencies.has(item)) throw new Error(ROW_FILTER_DEPENDENCY);
      calculationGroup.calculationItems = items.filter(i => i !== item);
      // What uses the group now gets another item (or none) where it chose this one: check it like a changed item.
      for (const rest of list(calculationGroup.calculationItems)) state.changed.set(rest, index);
      return { action: change.action, object: `'${String(group.name)}' ${String(item.name)}` };
    }
  }
}

const RLS_RELATIONSHIP =
  'The model has row-level security, and its roles filter through the relationships: removing, deactivating or narrowing one could let a role see more rows, which this server never changes. Change it in Power BI Desktop.';

/** Refuses when an expression activates the relationship with USERELATIONSHIP. */
function relationshipInUse(model: Raw, relationship: Raw): void {
  const ends = [qualifiedPattern(String(relationship.fromTable), String(relationship.fromColumn)), qualifiedPattern(String(relationship.toTable), String(relationship.toColumn))];
  const user = allExpressions(model).find(e => /USERELATIONSHIP/i.test(e.text) && ends.some(p => matches(p, e.text)));
  if (user) throw new Error(`The relationship is used with USERELATIONSHIP in ${user.label}; change that first.`);
}

function relationshipLabel(relationship: Raw): string {
  return `'${String(relationship.fromTable)}'[${String(relationship.fromColumn)}] -> '${String(relationship.toTable)}'[${String(relationship.toColumn)}]`;
}

function findRelationship(model: Raw, ref: { fromTable: string; fromColumn: string; toTable: string; toColumn: string }): Raw | undefined {
  return list(model.relationships).find(
    r =>
      (same(String(r.fromTable), ref.fromTable) && same(String(r.fromColumn), ref.fromColumn) && same(String(r.toTable), ref.toTable) && same(String(r.toColumn), ref.toColumn)) ||
      (same(String(r.fromTable), ref.toTable) && same(String(r.fromColumn), ref.toColumn) && same(String(r.toTable), ref.fromTable) && same(String(r.toColumn), ref.fromColumn)),
  );
}

/** Where a column is used, as a phrase, or undefined. */
function columnUse(model: Raw, table: Raw, column: Raw): string | undefined {
  const tableName = String(table.name);
  const name = String(column.name);
  if (list(model.relationships).some(r => (same(String(r.fromTable), tableName) && same(String(r.fromColumn), name)) || (same(String(r.toTable), tableName) && same(String(r.toColumn), name)))) {
    return 'a relationship';
  }
  if (list(table.hierarchies).some(h => list(h.levels).some(l => same(String(l.column), name)))) return 'a hierarchy';
  if (list(table.columns).some(c => c !== column && typeof c.sortByColumn === 'string' && same(c.sortByColumn, name))) return 'the sorting of another column';
  const perspective = usedInPerspective(model, tableName, 'columns', name);
  if (perspective) return `the perspective "${perspective}"`;
  const role = columnSecuredBy(model, tableName, name);
  if (role) return `the column-level security of the role "${role}"`;
  // Named with its table, or without it (in a row context, `[Name]` may mean this column from any expression).
  const qualified = qualifiedPattern(tableName, name);
  const bare = unqualifiedPattern(name, model);
  const user = allExpressions(model, column).find(e => matches(qualified, e.text) || bare.test(e.text));
  return user?.label;
}

function renameColumn(model: Raw, table: Raw, column: Raw, newName: string): void {
  const tableName = String(table.name);
  const oldName = String(column.name);
  if (findIn(list(table.columns), newName)) throw new Error(`The table already has a column "${newName}".`);
  if (allMeasures(model).some(m => same(String(m.measure.name), newName) || same(String(m.measure.name), oldName))) {
    throw new Error(`A measure has the name "${allMeasures(model).some(m => same(String(m.measure.name), newName)) ? newName : oldName}", so references cannot be told apart: rename it in Power BI Desktop.`);
  }
  const perspective = usedInPerspective(model, tableName, 'columns', oldName);
  if (perspective) throw new Error(`The column is in the perspective "${perspective}", which this server does not change.`);
  const role = columnSecuredBy(model, tableName, oldName);
  if (role) throw new Error(`The column has column-level security in the role "${role}", which this server never changes.`);
  const qualified = qualifiedPattern(tableName, oldName);
  const bare = unqualifiedPattern(oldName, model);
  for (const e of protectedExpressions(model)) {
    if (matches(qualified, e.text) || bare.test(e.text)) throw new Error(`The column is used in ${e.label}, which this server never changes.`);
  }
  // `[Old]` without a table is rewritten only in a calculated column of the same table, where it can only mean this
  // column. Anywhere else it may name another table's column or a column made inside the expression.
  for (const e of editableExpressions(model)) {
    if (list(table.columns).includes(e.owner)) continue;
    if (bare.test(str(e.owner[e.key]) ?? '')) {
      throw new Error(`The column is named without its table in ${e.label}, so the reference cannot be told apart: write it as '${tableName}'[${oldName}] first, or rename it in Power BI Desktop.`);
    }
  }
  const replacement = `'${escapeQuote(tableName)}'[${escapeBracket(newName)}]`;
  for (const e of editableExpressions(model)) {
    const text = str(e.owner[e.key]);
    if (!text) continue;
    let next = text.replace(qualifiedPattern(tableName, oldName), replacement);
    // A calculated column may name a column of its own table without the table.
    if (list(table.columns).includes(e.owner)) next = bare.replace(next, `[${escapeBracket(newName)}]`);
    if (next !== text) e.owner[e.key] = next;
  }
  for (const r of list(model.relationships)) {
    if (same(String(r.fromTable), tableName) && same(String(r.fromColumn), oldName)) r.fromColumn = newName;
    if (same(String(r.toTable), tableName) && same(String(r.toColumn), oldName)) r.toColumn = newName;
  }
  for (const h of list(table.hierarchies)) for (const l of list(h.levels)) if (same(String(l.column), oldName)) l.column = newName;
  for (const c of list(table.columns)) if (typeof c.sortByColumn === 'string' && same(c.sortByColumn, oldName)) c.sortByColumn = newName;
  renameInCultures(model, tableName, 'columns', oldName, newName);
  column.name = newName;
}

// ---- Translations ----

function cultureTable(model: Raw, culture: Raw, tableName: string, create: boolean): Raw | undefined {
  const translations = asObject(culture.translations);
  if (create && !culture.translations) culture.translations = translations;
  const translatedModel = asObject(translations.model);
  if (create && !translations.model) {
    translations.model = translatedModel;
    translatedModel.name = typeof model.name === 'string' ? model.name : 'Model';
  }
  const list_ = create ? ensureList(translatedModel, 'tables') : list(translatedModel.tables);
  let table = findIn(list_, tableName);
  if (!table && create) {
    table = { name: tableName };
    list_.push(table);
  }
  return table;
}

function eachCultureTable(model: Raw, tableName: string, work: (table: Raw) => void): void {
  for (const culture of list(model.cultures)) {
    const table = cultureTable(model, culture, tableName, false);
    if (table) work(table);
  }
}

function renameInCultures(model: Raw, tableName: string, kind: string, oldName: string, newName: string): void {
  eachCultureTable(model, tableName, table => {
    for (const item of list(table[kind])) if (same(String(item.name), oldName)) item.name = newName;
  });
}

function removeFromCultures(model: Raw, tableName: string, kind: string, name: string): void {
  eachCultureTable(model, tableName, table => {
    if (Array.isArray(table[kind])) table[kind] = list(table[kind]).filter(item => !same(String(item.name), name));
  });
}

function moveInCultures(model: Raw, fromTable: string, toTable: string, name: string): void {
  for (const culture of list(model.cultures)) {
    const from = cultureTable(model, culture, fromTable, false);
    const entry = from ? findIn(list(from.measures), name) : undefined;
    if (!from || !entry) continue;
    from.measures = list(from.measures).filter(item => item !== entry);
    ensureList(cultureTable(model, culture, toTable, true) as Raw, 'measures').push(entry);
  }
}

function setTranslation(model: Raw, change: Extract<ModelChange, { action: 'set_translation' }>): Applied {
  const table = requireTable(model, change.table);
  const tableName = String(table.name);
  let objectName = tableName;
  if (change.objectType !== 'table') {
    if (!change.name) throw new Error('Give the name of the column, measure or hierarchy to translate.');
    const kind = change.objectType === 'column' ? 'columns' : change.objectType === 'measure' ? 'measures' : 'hierarchies';
    const target = findIn(list(table[kind]), change.name);
    if (!target) throw new Error(`There is no ${change.objectType} "${change.name}" in the table "${tableName}".`);
    objectName = String(target.name);
  }
  if (change.caption === undefined && change.description === undefined && change.displayFolder === undefined) {
    throw new Error('Give a caption, a description or a display folder to translate.');
  }
  const cultures = ensureList(model, 'cultures');
  let culture = cultures.find(c => String(c.name).toLowerCase() === change.culture.toLowerCase());
  if (!culture) {
    culture = { name: change.culture };
    cultures.push(culture);
  }
  const translatedTable = cultureTable(model, culture, tableName, true) as Raw;
  let entry = translatedTable;
  if (change.objectType !== 'table') {
    const kind = change.objectType === 'column' ? 'columns' : change.objectType === 'measure' ? 'measures' : 'hierarchies';
    const entries = ensureList(translatedTable, kind);
    entry = findIn(entries, objectName) ?? (entries.push({ name: objectName }), entries[entries.length - 1] as Raw);
  }
  setText(entry, 'translatedCaption', change.caption);
  setText(entry, 'translatedDescription', change.description);
  if (change.objectType !== 'table') setText(entry, 'translatedDisplayFolder', change.displayFolder);
  return { action: change.action, object: `${change.culture} ${change.objectType === 'table' ? `'${tableName}'` : `'${tableName}' ${objectName}`}` };
}

// ---- DAX check ----

function measureRef(table: string, name: string): string {
  return `'${escapeQuote(table)}'[${escapeBracket(name)}]`;
}

/** Runs a check query: null when Power BI accepted it, else the kind of DAX error. */
async function daxVerdict(client: UpstreamClient, workspaceId: string, datasetId: string, query: string): Promise<DaxErrorClass | null> {
  try {
    const answer = asObject(
      await client.executeQueries(`${datasetPath(workspaceId, datasetId)}/executeQueries`, {
        queries: [{ query }],
        serializerSettings: { includeNulls: true },
      }),
    );
    const first = Array.isArray(answer.results) ? asObject(answer.results[0]) : {};
    if (answer.error === undefined && first.error === undefined && Array.isArray(answer.results)) return null;
    return classifyDaxError([answer.error, first.error]);
  } catch (error) {
    if (error instanceof PowerbiHttpError && error.status === 400) return error.daxError ?? 'other';
    if (error instanceof PowerbiHttpError && error.daxError === 'timeout') return 'timeout';
    throw Object.assign(error as Error, {
      message: `The DAX check could not run, so nothing was changed. It needs Build permission on the model and the tenant setting that allows DAX queries through the API (only the host that runs this server can turn the check off). ${(error as Error).message}`,
    });
  }
}

function columnDefine(check: DaxCheck): string {
  return `COLUMN ${measureRef(check.table, check.checkName ?? check.name)} = ${check.expression}`;
}

/**
 * The measures, with the calculated columns they may use defined in the query too. Each measure is wrapped in IFERROR
 * and the row filtered away: Power BI binds every name and checks the syntax, but nothing is computed, and a measure
 * that is valid but errors at the grand total is not refused.
 */
function measureQuery(measures: DaxCheck[], columns: DaxCheck[]): string {
  const defines = [...columns.map(columnDefine), ...measures.map(m => `MEASURE ${measureRef(m.table, m.name)} = ${m.expression}`)].join('\n');
  const row = measures.map((m, i) => `"c${i}", IFERROR(${measureRef(m.table, m.name)}, BLANK())`).join(', ');
  return `DEFINE\n${defines}\nEVALUATE FILTER(ROW(${row}), FALSE())`;
}

/** A calculated column, with the other new columns that passed defined before it. */
function columnQuery(check: DaxCheck, columns: DaxCheck[], measures: DaxCheck[] = []): string {
  const defines = [...measures.map(m => `MEASURE ${measureRef(m.table, m.name)} = ${m.expression}`), ...[...columns, check].map(columnDefine)].join('\n');
  return `DEFINE\n${defines}\nEVALUATE TOPN(1, SELECTCOLUMNS('${escapeQuote(check.table)}', "c", ${measureRef(check.table, check.checkName ?? check.name)}))`;
}

/** The most DAX queries one call makes to find the rows at fault. */
const MAX_CHECK_QUERIES = 60;

/**
 * Lets Power BI check every new or changed measure and calculated column with DAX queries. Columns first (each with
 * the columns that passed before it), then all measures in one query with the columns that passed; only when that
 * fails, measures again in rounds until no more pass, so a measure that uses one later in the call is not refused
 * wrongly. Returns the rows Power BI did not accept and how many objects were checked.
 */
async function checkDax(client: UpstreamClient, workspaceId: string, datasetId: string, checks: DaxCheck[]): Promise<{ rejected: Map<number, DaxErrorClass>; unchecked: Set<number>; checked: number }> {
  const rejected = new Map<number, DaxErrorClass>();
  const unchecked = new Set<number>();
  // The last check per object wins: a later row may change the same measure again.
  const latest = new Map<string, DaxCheck>();
  for (const check of checks) latest.set(`${check.kind}:${check.table.toLowerCase()}:${check.name.toLowerCase()}`, check);
  const measures = [...latest.values()].filter(c => c.kind === 'measure');
  const columns = [...latest.values()].filter(c => c.kind === 'column');
  let queries = 0;
  // The kind of error of the last query that failed: what a row refused after it is told.
  let lastError: DaxErrorClass = 'other';
  const accepted = async (query: string) => {
    queries += 1;
    const verdict = await daxVerdict(client, workspaceId, datasetId, query);
    if (verdict !== null) lastError = verdict;
    return verdict === null;
  };
  const passedColumns: DaxCheck[] = [];
  for (const column of columns) {
    // A new column defined under its own name; an existing one is checked under another name and not reused.
    // With the new and changed measures defined, so a column may use one; if that fails, without them, so a measure
    // with an error of its own (checked below) does not make the column fail.
    const earlier = passedColumns.filter(c => c.checkName === undefined);
    const ok = (measures.length > 0 && (await accepted(columnQuery(column, earlier, measures)))) || (await accepted(columnQuery(column, earlier)));
    if (ok) passedColumns.push(column);
    else rejected.set(column.index, lastError);
  }
  const usable = passedColumns.filter(c => c.checkName === undefined);
  if (measures.length > 0 && !(await accepted(measureQuery(measures, usable)))) {
    const passed: DaxCheck[] = [];
    let open = [...measures];
    const lastErrors = new Map<DaxCheck, DaxErrorClass>();
    let progress = true;
    while (open.length > 0 && progress && queries < MAX_CHECK_QUERIES) {
      progress = false;
      for (const measure of [...open]) {
        if (queries >= MAX_CHECK_QUERIES) break;
        if (await accepted(measureQuery([...passed, measure], usable))) {
          passed.push(measure);
          open = open.filter(m => m !== measure);
          progress = true;
        } else {
          lastErrors.set(measure, lastError);
        }
      }
    }
    // Rounds without progress mean Power BI refused them; a stop at the limit means some were never checked.
    for (const measure of open) {
      if (progress) unchecked.add(measure.index);
      else rejected.set(measure.index, lastErrors.get(measure) ?? 'other');
    }
  }
  return { rejected, unchecked, checked: latest.size };
}
// ---- The tools ----

function refused(rows: Array<{ index: number; reason: string }>): never {
  throw new BatchRefusedError(
    `Nothing was changed. ${rows.map(row => `Row ${row.index}: ${row.reason}`).join(' ')}`,
  );
}

/** A part's text as JSON when it is JSON (so whitespace and key order do not count), else as it is. */
function jsonOrText(text: string): unknown {
  try {
    return JSON.parse(text.replace(/^﻿/, '')) as unknown;
  } catch {
    return text;
  }
}

/** The definition as read, in a form to compare: model.bim and JSON parts canonically, other parts as text (by path). */
function definitionFingerprint(definition: Definition): { bim: string; roles: string; others: string } {
  return {
    bim: canonical(definition.bim),
    roles: canonical(definition.model.roles ?? null),
    others: canonical(
      definition.parts
        .filter(part => part.path !== 'model.bim')
        .map(part => ({ path: part.path, payload: jsonOrText(decode(part.payload)) }))
        .sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0)),
    ),
  };
}

async function unchangedSinceRead(client: UpstreamClient, workspaceId: string, datasetId: string, asRead: ReturnType<typeof definitionFingerprint>): Promise<void> {
  let now: ReturnType<typeof definitionFingerprint>;
  try {
    now = definitionFingerprint(await readDefinition(client, workspaceId, datasetId));
  } catch (error) {
    // The error itself is kept, so a host still sees its HTTP status.
    throw Object.assign(error as Error, {
      message: `Nothing was changed: the model could not be read again just before writing, to see that no one changed it meanwhile. ${(error as Error).message}`,
    });
  }
  if (now.roles !== asRead.roles) {
    throw new BatchRefusedError('Nothing was changed: the model\'s security roles were changed while this call was being checked. Read the model again and send the changes again.');
  }
  if (now.bim !== asRead.bim || now.others !== asRead.others) {
    throw new BatchRefusedError('Nothing was changed: someone changed the model while this call was being checked, and writing now would overwrite that. Read the model again and send the changes again.');
  }
}

export async function changeModel(
  client: UpstreamClient,
  input: { workspaceId: string; datasetId: string; items: ModelChange[] },
) {
  const definition = await readDefinition(client, input.workspaceId, input.datasetId);
  const asRead = definitionFingerprint(definition);
  const before = protectedView(definition.model, new Set());
  const state: ChangeState = {
    model: definition.model,
    checks: [],
    newTables: new Set(),
    notes: new Set(),
    renamed: [],
    rowFilterDependencies: rowFilterDependencies(definition.model),
    calculated: [],
    changed: new Map(),
    relationshipRows: [],
  };
  const securedBefore = rowSecuredTables(definition.model);
  const applied: Applied[] = [];
  const problems: Array<{ index: number; reason: string }> = [];
  input.items.forEach((change, index) => {
    try {
      const before = beforeValues(state.model, change);
      const result = applyChange(state, change, index);
      applied.push(before ? { ...result, before } : result);
    } catch (error) {
      problems.push({ index, reason: error instanceof Error ? error.message : String(error) });
    }
  });
  // A calculated column is computed without row-level security: checked once every row is in, so a measure or
  // relationship made later in the call counts too.
  const secured = new Set([...securedBefore, ...rowSecuredTables(definition.model)]);
  for (const { table, column, index } of state.calculated) {
    if (problems.some(p => p.index === index)) continue;
    const leak = calculatedColumnLeak(definition.model, table, str(column.expression) ?? '', secured);
    if (leak) problems.push({ index, reason: leak });
  }
  // Calculated columns and tables already in the model, through what this call changes under them.
  const own = new Set(state.calculated.map(c => c.column));
  for (const problem of indirectLeaks(definition.model, state.changed, state.relationshipRows, securedBefore, secured, own)) {
    if (!problems.some(p => p.index === problem.index)) problems.push(problem);
  }
  problems.sort((a, b) => a.index - b.index);
  if (problems.length > 0) refused(problems);

  // The guard: nothing this server never changes may differ. A new table can only be a calculation group, and only
  // under a name no table had (create_calculation_group refuses a name in use).
  if (protectedView(definition.model, state.newTables) !== before) {
    throw new BatchRefusedError(
      'Nothing was changed: the changes would also have touched a part of the model this server never changes (security roles, data sources, queries, partitions or model settings).',
    );
  }

  let daxChecked = 0;
  // Only the host may turn the check off (POWERBI_SKIP_DAX_CHECK or the instance policy), never the caller.
  if (!daxCheckSkipped() && state.checks.length > 0) {
    // A new name from this call is not in the model Power BI checks against: those rows go in a call of their own.
    const early = state.checks.filter(c => state.renamed.some(name => matches(bracketPattern(name), c.expression)));
    if (early.length > 0) {
      refused(
        [...new Set(early.map(c => c.index))].sort((a, b) => a - b).map(index => ({
          index,
          reason: 'The expression uses a name given in the same call, which Power BI cannot check yet: rename in one call, then change the expression in the next.',
        })),
      );
    }
    const { rejected, unchecked, checked } = await checkDax(client, input.workspaceId, input.datasetId, state.checks);
    daxChecked = checked;
    if (rejected.size > 0 || unchecked.size > 0) {
      refused([
        ...[...unchecked].map(index => ({
          index,
          reason: 'The DAX check stopped before this row was checked, because many rows depend on each other: send fewer rows per call.',
        })),
        ...[...rejected].map(([index, kind]) => ({
          index,
          // A check that took too long says nothing about the expression: the row was not checked.
          reason:
            kind === 'timeout'
              ? 'Power BI took too long to check this row\'s DAX (DAX error: timeout), so it was not checked and nothing was changed. Try again, or send fewer rows per call.'
              : daxErrorSentence(kind, 'powerbi_model_definition lists the names.'),
        })),
      ].sort((a, b) => a.index - b.index));
    }
  }

  // The whole definition is written back, so a change someone made after it was read (above all to the security
  // roles) would be overwritten. Read it again just before writing and stop when it differs.
  await unchangedSinceRead(client, input.workspaceId, input.datasetId, asRead);

  definition.bim.model = definition.model;
  const parts = definition.parts.map(part =>
    part.path === 'model.bim' ? { path: part.path, payload: encode(JSON.stringify(definition.bim, null, 2)), payloadType: 'InlineBase64' } : part,
  );
  const outcome = (status: 'ok' | 'failed' | 'unknown', reason?: string, httpStatus?: number): BatchOutcome & { daxChecked: number; notes: string[] } => ({
    total: input.items.length,
    ok: status === 'ok' ? input.items.length : 0,
    failed: status === 'failed' ? input.items.length : 0,
    unknown: status === 'unknown' ? input.items.length : 0,
    items: applied.map((result, index) => ({
      index,
      status,
      ...(status === 'ok' ? { result } : {}),
      ...(reason ? { reason } : {}),
      ...(httpStatus ? { httpStatus } : {}),
    })),
    daxChecked,
    notes: status === 'ok' ? [...state.notes] : [],
  });
  try {
    await client.fabricOperation(`${fabricModelPath(input.workspaceId, input.datasetId)}/updateDefinition`, { definition: { parts } });
  } catch (error) {
    const reason = definitionFailure(error, true);
    if (error instanceof PowerbiHttpError && error.status >= 400 && error.status < 500 && error.status !== 408) {
      return outcome('failed', reason ?? `Power BI refused the change (HTTP ${error.status}). Nothing was changed.`, error.status);
    }
    if (error instanceof FabricOperationError) return outcome('failed', reason ?? 'Power BI could not apply the changes. Nothing was changed.');
    if (error instanceof FabricOperationUnconfirmedError) {
      return outcome('unknown', 'Power BI accepted the changes, but how it ended could not be read; they may have been applied. Read the model with powerbi_model_definition before trying again.');
    }
    if (error instanceof FabricOperationPendingError) {
      return outcome('unknown', 'Power BI had not finished applying the changes; they may still be applied. Read the model with powerbi_model_definition before trying again.');
    }
    const status = error instanceof PowerbiHttpError ? error.status : undefined;
    return outcome('unknown', 'No answer came from Power BI; the changes may have been applied. Read the model with powerbi_model_definition before trying again.', status);
  }
  return outcome('ok');
}

// ---- Reading the model ----

const measureOut = z.strictObject({
  name: z.string(),
  expression: z.string().nullable(),
  formatString: z.string().nullable(),
  displayFolder: z.string().nullable(),
  description: z.string().nullable(),
  isHidden: z.boolean(),
});

const columnOut = z.strictObject({
  name: z.string(),
  kind: z.enum(['data', 'calculated', 'other']),
  dataType: z.string().nullable(),
  expression: z.string().nullable().describe('For a calculated column.'),
  formatString: z.string().nullable(),
  displayFolder: z.string().nullable(),
  description: z.string().nullable(),
  isHidden: z.boolean(),
  sortByColumn: z.string().nullable(),
  dataCategory: z.string().nullable(),
  summarizeBy: z.string().nullable(),
});

export const modelDefinitionOutputShape = {
  datasetId: z.string(),
  compatibilityLevel: z.number().nullable(),
  tables: z.array(
    z.strictObject({
      name: z.string(),
      description: z.string().nullable(),
      isHidden: z.boolean(),
      isCalculationGroup: z.boolean(),
      columns: z.array(columnOut),
      measures: z.array(measureOut),
      hierarchies: z.array(z.strictObject({ name: z.string(), levels: z.array(z.strictObject({ name: z.string(), column: z.string() })) })),
      calculationItems: z.array(z.strictObject({ name: z.string(), expression: z.string().nullable(), formatStringExpression: z.string().nullable(), ordinal: z.number().nullable() })),
    }),
  ),
  relationships: z.array(
    z.strictObject({
      fromTable: z.string(),
      fromColumn: z.string(),
      toTable: z.string(),
      toColumn: z.string(),
      isActive: z.boolean(),
      crossFilteringBehavior: z.string(),
      fromCardinality: z.string(),
      toCardinality: z.string(),
    }),
  ),
  cultures: z.array(z.string()).describe('Languages the model has translations for.'),
  securityRoles: z.number().int().describe('How many row-level security roles the model has (not shown, never changed here).'),
};

export const modelDefinitionInputShape = {
  tableNameContains: z.string().trim().min(1).max(200).optional().describe('Only tables whose name contains this text.'),
  includeExpressions: z.boolean().optional().describe('Include the DAX of measures, calculated columns and calculation items (default true).'),
};

export async function modelDefinition(
  client: UpstreamClient,
  input: { workspaceId: string; datasetId: string; tableNameContains?: string; includeExpressions?: boolean },
) {
  const { model, bim } = await readDefinition(client, input.workspaceId, input.datasetId);
  const withDax = input.includeExpressions !== false;
  const dax = (value: unknown) => (withDax ? str(value) : null);
  const needle = input.tableNameContains?.toLowerCase();
  const nullable = (value: unknown) => (typeof value === 'string' && value !== '' ? value : null);
  return {
    datasetId: input.datasetId,
    compatibilityLevel: typeof bim.compatibilityLevel === 'number' ? bim.compatibilityLevel : null,
    tables: tables(model)
      .filter(table => needle === undefined || String(table.name).toLowerCase().includes(needle))
      .map(table => ({
        name: String(table.name),
        description: nullable(table.description),
        isHidden: table.isHidden === true,
        isCalculationGroup: Boolean(table.calculationGroup),
        columns: list(table.columns)
          .filter(column => column.type !== 'rowNumber')
          .map(column => ({
            name: String(column.name),
            kind: isCalculated(column) ? ('calculated' as const) : column.type === undefined || column.type === 'data' ? ('data' as const) : ('other' as const),
            dataType: nullable(column.dataType),
            expression: isCalculated(column) ? dax(column.expression) : null,
            formatString: nullable(column.formatString),
            displayFolder: nullable(column.displayFolder),
            description: nullable(column.description),
            isHidden: column.isHidden === true,
            sortByColumn: nullable(column.sortByColumn),
            dataCategory: nullable(column.dataCategory),
            summarizeBy: nullable(column.summarizeBy),
          })),
        measures: list(table.measures).map(measure => ({
          name: String(measure.name),
          expression: dax(measure.expression),
          formatString: nullable(measure.formatString),
          displayFolder: nullable(measure.displayFolder),
          description: nullable(measure.description),
          isHidden: measure.isHidden === true,
        })),
        hierarchies: list(table.hierarchies).map(h => ({
          name: String(h.name),
          levels: list(h.levels).map(l => ({ name: String(l.name), column: String(l.column) })),
        })),
        calculationItems: list(asObject(table.calculationGroup).calculationItems).map(item => ({
          name: String(item.name),
          expression: dax(item.expression),
          formatStringExpression: dax(asObject(item.formatStringDefinition).expression),
          ordinal: typeof item.ordinal === 'number' ? item.ordinal : null,
        })),
      })),
    relationships: list(model.relationships).map(r => ({
      fromTable: String(r.fromTable),
      fromColumn: String(r.fromColumn),
      toTable: String(r.toTable),
      toColumn: String(r.toColumn),
      isActive: r.isActive !== false,
      crossFilteringBehavior: typeof r.crossFilteringBehavior === 'string' ? r.crossFilteringBehavior : 'oneDirection',
      fromCardinality: typeof r.fromCardinality === 'string' ? r.fromCardinality : 'many',
      toCardinality: typeof r.toCardinality === 'string' ? r.toCardinality : 'one',
    })),
    cultures: list(model.cultures).map(c => String(c.name)),
    securityRoles: list(model.roles).length,
  };
}
