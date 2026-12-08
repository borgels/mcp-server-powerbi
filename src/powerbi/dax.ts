import { z } from 'zod/v4';
import { classifyDaxError, daxErrorSentence, PowerbiHttpError, type DaxErrorClass } from '../errors.js';
import type { UpstreamClient } from './client.js';
import { asObject, datasetPath } from './resources.js';

/**
 * DAX queries through Power BI's Execute Queries API
 * (https://learn.microsoft.com/en-us/rest/api/power-bi/datasets/execute-queries): one query per call, at most
 * 100,000 rows, 1,000,000 values or 15 MB per query, 120 queries per minute per person. The person needs Read and
 * Build permission on the semantic model, and row-level security applies to them. The answer is
 * `{ results: [{ tables: [{ rows: [{ "Table[Column]": value, "[Measure]": value }] }] }] }`.
 */

export const DEFAULT_MAX_ROWS = 500;
export const MAX_ROWS = 10_000;
export const MAX_QUERY_LENGTH = 20_000;

const cell = z.union([z.string(), z.number(), z.boolean(), z.null()]);

const queryResultFields = {
  columns: z.array(z.string()).describe('The column names, in the order of the values in each row.'),
  rows: z.array(z.array(cell)).describe('One array of values per row, in the order of columns.'),
  rowCount: z.number().int().describe('Rows Power BI returned (before maxRows).'),
  truncated: z.boolean().describe('True when more rows were returned than maxRows; only the first maxRows are given.'),
};

export const queryOutputShape = queryResultFields;

export const summarizeOutputShape = {
  ...queryResultFields,
  dax: z.string().describe('The DAX query that was run.'),
};

/** The fixed text for a query Power BI did not accept, of no kind we tell apart. Never Power BI's own text. */
export const QUERY_NOT_ACCEPTED =
  'Power BI did not accept the DAX query. Check the table, column and measure names (powerbi_model_columns lists the columns and measures) and the DAX syntax.';

const QUERY_NAMES = 'powerbi_model_columns lists the columns and measures.';

/** Our text for a DAX query Power BI refused, by the kind of error: it says the kind as `(DAX error: <kind>)`. */
export function queryNotAccepted(kind: DaxErrorClass): string {
  return kind === 'other' ? `${QUERY_NOT_ACCEPTED} (DAX error: other)` : daxErrorSentence(kind, QUERY_NAMES);
}

/** The kind of DAX error our text names, for a host that words it its own way; undefined when it names none. */
export function daxErrorOfText(text: string): DaxErrorClass | undefined {
  const kind = /\(DAX error: (syntax|unknown name|timeout|other)\)/.exec(text)?.[1];
  return kind === undefined ? undefined : (kind.replace(' ', '_') as DaxErrorClass);
}

type Cell = z.infer<typeof cell>;

function asCell(value: unknown): Cell {
  if (value === null || value === undefined) return null;
  if (typeof value === 'string' || typeof value === 'boolean') return value;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  return JSON.stringify(value);
}

/** The rows of the first table of the first result, as columns and value arrays. */
export function tableOf(answer: unknown, maxRows: number) {
  const top = asObject(answer);
  const results = Array.isArray(top.results) ? top.results.map(asObject) : [];
  const first = results[0];
  if (top.error !== undefined || first === undefined || first.error !== undefined) {
    throw new Error(queryNotAccepted(classifyDaxError([top.error, first?.error])));
  }
  const tables = Array.isArray(first.tables) ? first.tables.map(asObject) : [];
  const rawRows = Array.isArray(tables[0]?.rows) ? (tables[0]?.rows as unknown[]).map(asObject) : [];
  const columns: string[] = [];
  const seen = new Set<string>();
  for (const row of rawRows) {
    for (const key of Object.keys(row)) {
      if (!seen.has(key)) {
        seen.add(key);
        columns.push(key);
      }
    }
  }
  const kept = rawRows.slice(0, maxRows);
  return {
    columns,
    rows: kept.map(row => columns.map(column => asCell(row[column]))),
    rowCount: rawRows.length,
    truncated: rawRows.length > maxRows,
  };
}

async function execute(client: UpstreamClient, workspaceId: string | undefined, datasetId: string, dax: string) {
  try {
    return await sendQuery(client, workspaceId, datasetId, dax);
  } catch (error) {
    // A refused query (400) or one Power BI stopped (timeout): say which kind of error, in our words.
    if (error instanceof PowerbiHttpError && error.daxError !== undefined && (error.status === 400 || error.daxError === 'timeout')) {
      throw Object.assign(error, { message: `${queryNotAccepted(error.daxError)} ${error.message}` });
    }
    throw error;
  }
}

async function sendQuery(client: UpstreamClient, workspaceId: string | undefined, datasetId: string, dax: string) {
  return client.executeQueries(`${datasetPath(workspaceId, datasetId)}/executeQueries`, {
    queries: [{ query: dax }],
    serializerSettings: { includeNulls: true },
  });
}

export async function runQuery(
  client: UpstreamClient,
  input: { workspaceId?: string; datasetId: string; query: string; maxRows?: number },
) {
  const answer = await execute(client, input.workspaceId, input.datasetId, input.query);
  return tableOf(answer, input.maxRows ?? DEFAULT_MAX_ROWS);
}

// ---- Structured summaries: SUMMARIZECOLUMNS built from names, never from DAX text ----

/**
 * A table or column name. Any printable text: it is quoted in the query, never pasted in. Control characters are
 * refused.
 */
const nameSchema = z
  .string()
  .trim()
  .min(1)
  .max(128)
  .refine(value => !/[\u0000-\u001f\u007f]/.test(value), 'must not contain control characters');

export const columnRefSchema = z.strictObject({
  table: nameSchema.describe('Table name as in the model, e.g. "Sales".'),
  column: nameSchema.describe('Column name as in the model, e.g. "Region".'),
});

const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})$/;
const dateSchema = z
  .string()
  .regex(ISO_DATE, 'must be an ISO 8601 date (YYYY-MM-DD)')
  .refine(value => {
    const [y, m, d] = value.split('-').map(Number) as [number, number, number];
    const date = new Date(Date.UTC(y, m - 1, d));
    return date.getUTCFullYear() === y && date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
  }, 'is not a valid date');

export const filterSchema = z.union([
  z.strictObject({
    column: columnRefSchema,
    values: z
      .array(z.union([z.string().max(500), z.number().finite().gte(-1e15).lte(1e15), z.boolean()]))
      .min(1)
      .max(100)
      .describe('Keep only rows where the column has one of these values.'),
  }),
  z.strictObject({
    column: columnRefSchema.describe('A date column.'),
    from: dateSchema.optional().describe('First date, inclusive (YYYY-MM-DD).'),
    to: dateSchema.optional().describe('Last date, inclusive (YYYY-MM-DD).'),
  }).refine(value => value.from !== undefined || value.to !== undefined, 'give from, to or both'),
]);

export const summarizeInputShape = {
  measures: z
    .array(nameSchema)
    .min(1)
    .max(5)
    .describe('Names of measures already in the model, e.g. ["Sales Amount", "Gross Margin"]. Not DAX expressions.'),
  groupBy: z.array(columnRefSchema).max(4).optional().describe('Columns to group by, e.g. month and region.'),
  filters: z.array(filterSchema).max(10).optional(),
  topN: z.number().int().min(1).max(1000).optional().describe('Keep only the first N rows by orderBy.'),
  orderBy: nameSchema.optional().describe('A measure from measures to sort by (default the first).'),
  order: z.enum(['desc', 'asc']).optional().describe('Sort order (default desc).'),
};

export type ColumnRef = z.infer<typeof columnRefSchema>;
export type Filter = z.infer<typeof filterSchema>;

/** 'Table'[Column], with quotes and brackets escaped as DAX does: ' doubled in the table, ] doubled in the column. */
export function columnRef(ref: ColumnRef): string {
  return `'${ref.table.replaceAll("'", "''")}'[${ref.column.replaceAll(']', ']]')}]`;
}

/** [Measure], with ] doubled. */
export function measureRef(name: string): string {
  return `[${name.replaceAll(']', ']]')}]`;
}

/** A DAX string literal, with " doubled. */
export function stringLiteral(value: string): string {
  return `"${value.replaceAll('"', '""')}"`;
}

function literal(value: string | number | boolean): string {
  if (typeof value === 'boolean') return value ? 'TRUE()' : 'FALSE()';
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('A filter value must be a finite number.');
    // Plain decimal notation: DAX has no exponent form for every value String() could give.
    return Number.isInteger(value) ? String(value) : value.toFixed(10).replace(/0+$/, '').replace(/\.$/, '');
  }
  return stringLiteral(value);
}

function dateLiteral(value: string): string {
  const [, y, m, d] = ISO_DATE.exec(value) as RegExpExecArray;
  return `DATE(${Number(y)}, ${Number(m)}, ${Number(d)})`;
}

function filterTable(filter: Filter): string {
  const column = columnRef(filter.column);
  if ('values' in filter) {
    return `TREATAS({${filter.values.map(literal).join(', ')}}, ${column})`;
  }
  const conditions = [
    ...(filter.from !== undefined ? [`${column} >= ${dateLiteral(filter.from)}`] : []),
    // `to` is inclusive: on a column with date and time the whole last day counts, so it is "before the next day".
    ...(filter.to !== undefined ? [`${column} < ${dateLiteral(filter.to)} + 1`] : []),
  ];
  return `FILTER(ALL(${column}), ${conditions.join(' && ')})`;
}

/** The internal name of the n-th measure's result column; renamed to the measure's own name in the answer. */
const valueName = (index: number) => `__v${index + 1}`;

export interface SummarizeInput {
  measures: string[];
  groupBy?: ColumnRef[];
  filters?: Filter[];
  topN?: number;
  orderBy?: string;
  order?: 'desc' | 'asc';
}

/** The DAX query for a summary. Every name and value is quoted; nothing from the input is pasted in as DAX. */
export function summarizeDax(input: SummarizeInput): string {
  const orderIndex = input.orderBy === undefined ? 0 : input.measures.indexOf(input.orderBy);
  if (orderIndex < 0) throw new Error('orderBy must be one of measures.');
  const args = [
    ...(input.groupBy ?? []).map(columnRef),
    ...(input.filters ?? []).map(filterTable),
    ...input.measures.map((name, index) => `${stringLiteral(valueName(index))}, ${measureRef(name)}`),
  ];
  const table = `SUMMARIZECOLUMNS(${args.join(', ')})`;
  const direction = input.order === 'asc' ? 'ASC' : 'DESC';
  const orderColumn = `[${valueName(orderIndex)}]`;
  const body = input.topN === undefined ? table : `TOPN(${input.topN}, ${table}, ${orderColumn}, ${direction})`;
  // Sorted by Power BI itself, so the first rows are the right ones also when the answer is cut at MAX_ROWS (TOPN does
  // not sort its rows either).
  const ordered = input.topN !== undefined || input.orderBy !== undefined || input.order !== undefined;
  return ordered ? `EVALUATE\n${body}\nORDER BY ${orderColumn} ${direction}` : `EVALUATE\n${body}`;
}

function compare(a: Cell, b: Cell): number {
  if (a === b) return 0;
  if (a === null) return 1;
  if (b === null) return -1;
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  return String(a).localeCompare(String(b));
}

export async function summarize(
  client: UpstreamClient,
  input: SummarizeInput & { workspaceId?: string; datasetId: string; maxRows?: number },
) {
  const dax = summarizeDax(input);
  const answer = await execute(client, input.workspaceId, input.datasetId, dax);
  const all = tableOf(answer, MAX_ROWS);
  // The value columns come back as [__v1], [__v2], ...: give them the measures' own names.
  const columns = all.columns.map(column => {
    const match = /^\[__v(\d+)\]$/.exec(column);
    const index = match ? Number(match[1]) - 1 : -1;
    return index >= 0 && index < input.measures.length ? (input.measures[index] as string) : column;
  });
  const orderIndex = input.orderBy === undefined ? 0 : input.measures.indexOf(input.orderBy);
  const orderColumn = all.columns.indexOf(`[${valueName(orderIndex)}]`);
  const rows = [...all.rows];
  if (orderColumn >= 0 && (input.topN !== undefined || input.orderBy !== undefined || input.order !== undefined)) {
    const sign = input.order === 'asc' ? 1 : -1;
    rows.sort((a, b) => {
      const x = a[orderColumn] ?? null;
      const y = b[orderColumn] ?? null;
      // A row without a value comes last in either order.
      if (x === null || y === null) return x === y ? 0 : x === null ? 1 : -1;
      return sign * compare(x, y);
    });
  }
  const maxRows = input.maxRows ?? DEFAULT_MAX_ROWS;
  return {
    columns,
    rows: rows.slice(0, maxRows),
    rowCount: all.rowCount,
    truncated: all.truncated || rows.length > maxRows,
    dax,
  };
}

// ---- The model's tables and columns ----

export const modelColumnsOutputShape = {
  tables: z.array(
    z.strictObject({
      name: z.string(),
      columns: z.array(z.string()),
      measures: z
        .array(
          z.strictObject({
            name: z.string(),
            expression: z.string().nullable().describe('The DAX of the measure; Power BI gives it only to people who may change the model.'),
            formatString: z.string().nullable(),
            displayFolder: z.string().nullable(),
            description: z.string().nullable(),
            isHidden: z.boolean(),
          }),
        )
        .describe('The measures of the table, for powerbi_summarize and DAX queries.'),
    }),
  ),
  relationships: z
    .array(
      z.strictObject({
        fromTable: z.string(),
        fromColumn: z.string(),
        fromCardinality: z.string().nullable().describe('one or many, as Power BI gives it.'),
        toTable: z.string(),
        toColumn: z.string(),
        toCardinality: z.string().nullable(),
        crossFilteringBehavior: z.string().nullable().describe('Which way a filter flows, as Power BI gives it.'),
        isActive: z.boolean(),
      }),
    )
    .describe('How the tables are related.'),
  measuresListed: z.boolean().describe('False when Power BI did not list the measures for this person and model.'),
  relationshipsListed: z.boolean().describe('False when Power BI did not list the relationships for this person and model.'),
};

/** The DAX for the model's measures and relationships: INFO.VIEW functions, which anyone who may query the model can run. */
export const MODEL_MEASURES_DAX = 'EVALUATE INFO.VIEW.MEASURES()';
export const MODEL_RELATIONSHIPS_DAX = 'EVALUATE INFO.VIEW.RELATIONSHIPS()';

/** A value from a row of an INFO.VIEW table, by the first column name present (Power BI writes them as `[Name]`). */
function field(row: Cell[], columns: string[], ...names: string[]): Cell {
  for (const name of names) {
    const index = columns.findIndex(c => c === `[${name}]` || c.toLowerCase() === `[${name.toLowerCase()}]`);
    if (index >= 0) return row[index] ?? null;
  }
  return null;
}

const textOrNull = (value: Cell) => (typeof value === 'string' && value !== '' ? value : null);

/**
 * An INFO.VIEW table, or undefined when Power BI did not accept the query (the function is not offered for this model,
 * or not to this person). A timeout or any other failure (throttling, access to the model) is the answer.
 */
async function optionalTable(client: UpstreamClient, input: { workspaceId?: string; datasetId: string }, dax: string) {
  try {
    return tableOf(await execute(client, input.workspaceId, input.datasetId, dax), 100_000);
  } catch (error) {
    const kind = error instanceof PowerbiHttpError ? (error.status === 400 ? (error.daxError ?? 'other') : undefined) : error instanceof Error ? daxErrorOfText(error.message) : undefined;
    if (kind === undefined || kind === 'timeout') throw error;
    return undefined;
  }
}

/** The DAX for the model's columns. COLUMNSTATISTICS() lists tables and columns; it does not list measures. */
export const MODEL_COLUMNS_DAX = 'EVALUATE COLUMNSTATISTICS()';

export async function modelColumns(client: UpstreamClient, input: { workspaceId?: string; datasetId: string }) {
  const answer = await execute(client, input.workspaceId, input.datasetId, MODEL_COLUMNS_DAX);
  const table = tableOf(answer, 100_000);
  const tableIndex = table.columns.indexOf('[Table Name]');
  const columnIndex = table.columns.indexOf('[Column Name]');
  const byTable = new Map<string, string[]>();
  if (tableIndex >= 0 && columnIndex >= 0) {
    for (const row of table.rows) {
      const tableName = row[tableIndex];
      const columnName = row[columnIndex];
      if (typeof tableName !== 'string' || typeof columnName !== 'string') continue;
      // Power BI's own hidden row number column of every table is not a column anyone can use.
      if (columnName.startsWith('RowNumber-')) continue;
      const list = byTable.get(tableName) ?? [];
      list.push(columnName);
      byTable.set(tableName, list);
    }
  }
  // Measures and relationships through INFO.VIEW: readable by anyone who may query the model, no permission to change
  // it needed. A model or engine without them still gets its tables and columns.
  type Measure = { name: string; expression: string | null; formatString: string | null; displayFolder: string | null; description: string | null; isHidden: boolean };
  const measuresByTable = new Map<string, Measure[]>();
  // Both run at once; each is optional on its own, so a refused relationships query keeps the measures.
  const [measures, rels] = await Promise.all([
    optionalTable(client, input, MODEL_MEASURES_DAX),
    optionalTable(client, input, MODEL_RELATIONSHIPS_DAX),
  ]);
  for (const row of measures?.rows ?? []) {
    const columns = measures!.columns;
    const table = field(row, columns, 'Table', 'TableName');
    const name = field(row, columns, 'Name');
    if (typeof table !== 'string' || typeof name !== 'string') continue;
    const list = measuresByTable.get(table) ?? [];
    list.push({
      name,
      expression: textOrNull(field(row, columns, 'Expression')),
      formatString: textOrNull(field(row, columns, 'FormatString')),
      displayFolder: textOrNull(field(row, columns, 'DisplayFolder')),
      description: textOrNull(field(row, columns, 'Description')),
      isHidden: field(row, columns, 'IsHidden') === true,
    });
    measuresByTable.set(table, list);
  }
  const relationships = (rels?.rows ?? []).flatMap(row => {
    const columns = rels!.columns;
    const fromTable = field(row, columns, 'FromTable', 'FromTableName');
    const fromColumn = field(row, columns, 'FromColumn', 'FromColumnName');
    const toTable = field(row, columns, 'ToTable', 'ToTableName');
    const toColumn = field(row, columns, 'ToColumn', 'ToColumnName');
    if ([fromTable, fromColumn, toTable, toColumn].some(v => typeof v !== 'string')) return [];
    return [{
      fromTable: fromTable as string,
      fromColumn: fromColumn as string,
      fromCardinality: textOrNull(field(row, columns, 'FromCardinality')),
      toTable: toTable as string,
      toColumn: toColumn as string,
      toCardinality: textOrNull(field(row, columns, 'ToCardinality')),
      crossFilteringBehavior: textOrNull(field(row, columns, 'CrossFilteringBehavior')),
      isActive: field(row, columns, 'IsActive') !== false,
    }];
  });
  const measuresListed = measures !== undefined;
  const relationshipsListed = rels !== undefined;
  for (const table of measuresByTable.keys()) if (!byTable.has(table)) byTable.set(table, []);
  return {
    tables: [...byTable.entries()].map(([name, columns]) => ({ name, columns, measures: measuresByTable.get(name) ?? [] })),
    relationships,
    measuresListed,
    relationshipsListed,
  };
}
