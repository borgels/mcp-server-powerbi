import { z } from 'zod/v4';
import type { UpstreamClient } from './client.js';
import {
  columnRef,
  columnRefSchema,
  DEFAULT_MAX_ROWS,
  filterSchema,
  MAX_ROWS,
  measureRef,
  stringLiteral,
  summarizeDax,
  tableOf,
  type ColumnRef,
  type Filter,
} from './dax.js';
import { countryOf, geoKindOf, type GeoKind } from './geo.js';
import { datasetPath } from './resources.js';

/**
 * Chart-ready data: measures of a semantic model shaped so that an AI app can draw a chart or a map itself. Every
 * query is built from names (as powerbi_summarize), runs through Execute Queries as the signed-in person (row-level
 * security applies), and nothing is kept after the call. Power BI computes every value, also subtotals, the rest after
 * a top N and comparison periods, so a measure that does not add up (an average, a distinct count) stays correct.
 */

export const MAX_PERIODS = 400;

/** The note on an answer Power BI cut short. */
export const INCOMPLETE_NOTE =
  'Incomplete: Power BI returned more rows than can be read, so rows and values can be missing anywhere; a missing or null value does not mean no value. Aggregate more (a coarser grain, fewer dimensions, filters or topN).';
const MAX_DIMENSIONS = 4;
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})$/;
const ISO_DATETIME = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?Z?$/;

type Cell = string | number | boolean | null;
type Grain = 'day' | 'week' | 'month' | 'quarter' | 'year';
type CompareKind = 'previous_period' | 'previous_year';

const nameSchema = z
  .string()
  .trim()
  .min(1)
  .max(128)
  .refine(value => !/[\u0000-\u001f\u007f]/.test(value), 'must not contain control characters');

const dateSchema = z
  .string()
  .regex(ISO_DATE, 'must be an ISO 8601 date (YYYY-MM-DD)')
  .refine(value => {
    const [y, m, d] = value.split('-').map(Number) as [number, number, number];
    const date = new Date(Date.UTC(y, m - 1, d));
    return date.getUTCFullYear() === y && date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
  }, 'is not a valid date');

export const chartInputShape = {
  measures: z
    .array(nameSchema)
    .min(1)
    .max(5)
    .describe('Names of measures already in the model, e.g. ["Sales Amount", "Budget"]. Not DAX expressions.'),
  groupBy: z
    .array(columnRefSchema)
    .max(MAX_DIMENSIONS)
    .optional()
    .describe('Dimension columns, e.g. country and product category. With hierarchy: the levels, outermost first.'),
  filters: z.array(filterSchema).max(10).optional(),
  time: z
    .strictObject({
      column: columnRefSchema.describe('A date column, e.g. {"table":"Date","column":"Date"}.'),
      from: dateSchema.describe('First date, inclusive (YYYY-MM-DD).'),
      to: dateSchema.describe('Last date, inclusive (YYYY-MM-DD).'),
      grain: z
        .enum(['day', 'week', 'month', 'quarter', 'year'])
        .optional()
        .describe('Give one for a time series: one row per period (weeks start on Monday), empty periods as null. Leave out to only limit the data to the range.'),
    })
    .optional()
    .describe('The date range, and optionally a time series over it.'),
  compare: z
    .enum(['previous_period', 'previous_year'])
    .optional()
    .describe('Also compute every measure for the previous period of the same length, or the same dates a year earlier, with the change. Needs time.'),
  versus: nameSchema
    .optional()
    .describe('One of measures to compare the others with, e.g. "Budget": adds the difference and the ratio per row (actual against budget).'),
  hierarchy: z
    .boolean()
    .optional()
    .describe('The groupBy columns are levels of one hierarchy (e.g. country, region, city): adds subtotals per level and a grand total, for a treemap or sunburst. Not with a time grain or topN.'),
  topN: z
    .number()
    .int()
    .min(1)
    .max(100)
    .optional()
    .describe('Keep the first N members of the one groupBy column by orderBy, plus one row "Other" with the rest, computed by Power BI.'),
  orderBy: nameSchema.optional().describe('A measure from measures to sort by (default the first).'),
  order: z.enum(['desc', 'asc']).optional().describe('Sort order (default desc).'),
  units: z
    .record(z.string().min(1).max(128), z.string().trim().min(1).max(20))
    .optional()
    .describe('Unit per measure when known, e.g. {"Sales Amount":"EUR","Margin %":"%"}; given back on the measure field. Execute Queries does not return format strings.'),
};

// ---- The answer ----

const fieldSchema = z.strictObject({
  name: z.string().describe('The field name, unique in the answer; the order of fields is the order of the values in each row.'),
  role: z
    .enum(['time', 'dimension', 'level', 'measure', 'comparison', 'change', 'change_ratio', 'versus_difference', 'versus_ratio', 'geo_code'])
    .describe(
      'time: start of the period; dimension: a grouping column; level: hierarchy level (0 = grand total); measure: a measure; comparison: the measure in the comparison period; change: measure minus comparison; change_ratio: change divided by the absolute comparison value (0.12 = +12 %); versus_difference and versus_ratio: the same against the versus measure; geo_code: an ISO code added for a country dimension.',
    ),
  dataType: z.enum(['string', 'number', 'boolean', 'date', 'datetime', 'empty']).describe('The type of the values (date: YYYY-MM-DD).'),
  source: z.string().nullable().describe('The model column (Table[Column]) or measure the field comes from.'),
  geo: z
    .enum(['country', 'region', 'municipality', 'city', 'postal_code', 'latitude', 'longitude', 'iso_alpha2', 'iso_alpha3'])
    .nullable()
    .describe('What kind of place the field holds, when it holds one.'),
  unit: z.string().nullable().describe('The unit as the caller gave it, or "ratio" for a ratio.'),
});

export const chartOutputShape = {
  fields: z.array(fieldSchema),
  rows: z.array(z.array(z.union([z.string(), z.number(), z.boolean(), z.null()]))).describe('One array of values per row, in the order of fields.'),
  rowCount: z.number().int().describe('Rows before maxRows.'),
  truncated: z.boolean().describe('True when not every row is given (maxRows, or incomplete).'),
  incomplete: z
    .boolean()
    .describe('True when Power BI returned more rows than can be read: rows and values can be missing anywhere, and a null does not mean no value.'),
  time: z
    .strictObject({
      field: z.string().nullable().describe('The time field, for a time series.'),
      source: z.string(),
      from: z.string(),
      to: z.string(),
      grain: z.enum(['day', 'week', 'month', 'quarter', 'year']).nullable(),
      periods: z.number().int().nullable(),
      gapsFilled: z.boolean().describe('Every member has a row in every period (null: no value). False when the answer is incomplete or would be too large.'),
      partialFirst: z.boolean().describe('The first period starts after its usual start (the range starts mid-period).'),
      partialLast: z.boolean().describe('The last period ends before its usual end.'),
    })
    .nullable(),
  compare: z
    .strictObject({
      kind: z.enum(['previous_period', 'previous_year']),
      from: z.string(),
      to: z.string(),
      complete: z.boolean().describe('False when Power BI cut the comparison answer short: a null comparison may then be a missing value.'),
    })
    .nullable(),
  topN: z.strictObject({ n: z.number().int(), otherRow: z.boolean().describe('The last row is "Other": every member not in the top N.') }).nullable(),
  hierarchy: z.array(z.string()).nullable().describe('The dimension fields that form the hierarchy, outermost first; rows of every level, see the level field.'),
  suggestedViews: z.array(z.string()).describe('Views that fit this data. A hint, not a rule.'),
  notes: z.array(z.string()),
  dax: z.array(z.string()).describe('The DAX queries that were run.'),
};

type Field = z.infer<typeof fieldSchema>;

export interface ChartInput {
  workspaceId?: string;
  datasetId: string;
  measures: string[];
  groupBy?: ColumnRef[];
  filters?: Filter[];
  time?: { column: ColumnRef; from: string; to: string; grain?: Grain };
  compare?: CompareKind;
  versus?: string;
  hierarchy?: boolean;
  topN?: number;
  orderBy?: string;
  order?: 'desc' | 'asc';
  units?: Record<string, string>;
  maxRows?: number;
}

// ---- Dates (UTC, whole days) ----

function parseDate(value: string): Date {
  const [, y, m, d] = ISO_DATE.exec(value) as RegExpExecArray;
  return new Date(Date.UTC(Number(y), Number(m) - 1, Number(d)));
}

function isoDate(date: Date): string {
  return date.toISOString().slice(0, 10);
}

function addDays(date: Date, days: number): Date {
  return new Date(date.getTime() + days * 86_400_000);
}

/** Add months, keeping the day of month where it exists (31 March minus one month is 28 or 29 February). */
function addMonths(date: Date, months: number): Date {
  const y = date.getUTCFullYear();
  const m = date.getUTCMonth() + months;
  const first = new Date(Date.UTC(y, m, 1));
  const last = new Date(Date.UTC(first.getUTCFullYear(), first.getUTCMonth() + 1, 0)).getUTCDate();
  return new Date(Date.UTC(first.getUTCFullYear(), first.getUTCMonth(), Math.min(date.getUTCDate(), last)));
}

function addGrains(date: Date, grain: Grain, n: number): Date {
  switch (grain) {
    case 'day':
      return addDays(date, n);
    case 'week':
      return addDays(date, 7 * n);
    case 'month':
      return addMonths(date, n);
    case 'quarter':
      return addMonths(date, 3 * n);
    case 'year':
      return addMonths(date, 12 * n);
  }
}

/** The start of the period a date is in. */
function periodStart(date: Date, grain: Grain): Date {
  const y = date.getUTCFullYear();
  const m = date.getUTCMonth();
  switch (grain) {
    case 'day':
      return date;
    case 'week':
      return addDays(date, -((date.getUTCDay() + 6) % 7));
    case 'month':
      return new Date(Date.UTC(y, m, 1));
    case 'quarter':
      return new Date(Date.UTC(y, m - (m % 3), 1));
    case 'year':
      return new Date(Date.UTC(y, 0, 1));
  }
}

/** A period: its label (the usual start), and the days it covers in the range: [start, end). */
interface Period {
  label: Date;
  start: Date;
  end: Date;
}

export function periodsOf(from: string, to: string, grain: Grain): Period[] {
  const first = parseDate(from);
  const stop = addDays(parseDate(to), 1);
  const periods: Period[] = [];
  for (let label = periodStart(first, grain); label < stop; label = addGrains(label, grain, 1)) {
    if (periods.length >= MAX_PERIODS) {
      throw new Error(`The range has more than ${MAX_PERIODS} periods of a ${grain}. Choose a coarser grain or a shorter range.`);
    }
    const next = addGrains(label, grain, 1);
    periods.push({ label, start: label < first ? first : label, end: next > stop ? stop : next });
  }
  return periods;
}

/**
 * The comparison range: the same number of periods (or days) just before, or the same dates a year earlier.
 * `start` moves a first day, `end` an exclusive end (the day after a last day). A year earlier moves each day to the
 * same date, and 29 February to 28 February (so 28 and 29 February 2028 both compare with 28 February 2027). The
 * previous period moves the exclusive end, so it ends on the last day of a month or quarter: April compares with
 * 1-31 March, the first half year with 1 July-31 December.
 */
export function comparisonRange(
  from: string,
  to: string,
  kind: CompareKind,
  grain?: Grain,
): { from: string; to: string; start: (date: Date) => Date; end: (date: Date) => Date } {
  let start: (date: Date) => Date;
  let end: (date: Date) => Date;
  if (kind === 'previous_year' && grain === 'week') {
    // Whole weeks: 52 weeks earlier, so a week still starts on Monday.
    start = date => addDays(date, -364);
    end = start;
  } else if (kind === 'previous_year') {
    start = date => addMonths(date, -12);
    end = date => addDays(addMonths(addDays(date, -1), -12), 1);
  } else if (grain) {
    const count = periodsOf(from, to, grain).length;
    start = date => addGrains(date, grain, -count);
    end = start;
  } else {
    const days = Math.round((parseDate(to).getTime() - parseDate(from).getTime()) / 86_400_000) + 1;
    start = date => addDays(date, -days);
    end = start;
  }
  return { from: isoDate(start(parseDate(from))), to: isoDate(addDays(end(addDays(parseDate(to), 1)), -1)), start, end };
}

function dateDax(date: Date): string {
  return `DATE(${date.getUTCFullYear()}, ${date.getUTCMonth() + 1}, ${date.getUTCDate()})`;
}

// ---- DAX ----

const valueName = (index: number) => `__v${index + 1}`;

/** The fixed text when a top N member cannot be written exactly in DAX. */
export const TOP_MEMBER_NOT_EXACT =
  'topN with "Other" or compare needs members that can be written exactly in DAX (text, whole numbers, decimals, dates). Leave out topN or compare, or group by another column.';

/**
 * A member as Power BI returned it, written back as a DAX value of the same type: a date or date-time column's
 * value ("2026-01-01T00:00:00") as DATE(...) (+ TIME(...)), a decimal in its shortest exact form. A value that cannot
 * be written exactly refuses the call with TOP_MEMBER_NOT_EXACT instead of matching the wrong members.
 */
export function memberLiteral(value: Cell, asDate: boolean): string {
  if (value === null) return 'BLANK()';
  if (typeof value === 'boolean') return value ? 'TRUE()' : 'FALSE()';
  if (typeof value === 'number') {
    const text = String(value);
    if (!Number.isFinite(value) || /e/i.test(text)) throw new Error(TOP_MEMBER_NOT_EXACT);
    return text;
  }
  if (!asDate) return stringLiteral(value);
  const match = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})Z?$/.exec(value);
  if (!match) throw new Error(TOP_MEMBER_NOT_EXACT);
  const [, y, mo, d, h, mi, se] = match.map(Number) as number[];
  const date = `DATE(${y}, ${mo}, ${d})`;
  return h === 0 && mi === 0 && se === 0 ? date : `${date} + TIME(${h}, ${mi}, ${se})`;
}

/** Whether a dimension's members are dates or date-times, as Power BI returns them. */
const isDateMembers = (values: readonly Cell[]) => {
  const type = dataTypeOf(values);
  return type === 'date' || type === 'datetime';
};

function literal(value: Cell): string {
  if (value === null) return 'BLANK()';
  if (typeof value === 'boolean') return value ? 'TRUE()' : 'FALSE()';
  if (typeof value === 'number') {
    return Number.isInteger(value) ? String(value) : value.toFixed(10).replace(/0+$/, '').replace(/\.$/, '');
  }
  return stringLiteral(value);
}

/** The filter tables of a query: the caller's filters and the date range. */
function filterTables(input: ChartInput, range: { from: string; to: string } | undefined): Filter[] {
  const filters = [...(input.filters ?? [])];
  if (input.time && range) filters.push({ column: input.time.column, from: range.from, to: range.to });
  return filters;
}

/** A filter as a table expression (as powerbi_summarize builds it). */
function filterTable(filter: Filter): string {
  const column = columnRef(filter.column);
  if ('values' in filter) return `TREATAS({${filter.values.map(literal).join(', ')}}, ${column})`;
  const conditions = [
    ...(filter.from !== undefined ? [`${column} >= ${dateDax(parseDate(filter.from))}`] : []),
    ...(filter.to !== undefined ? [`${column} < ${dateDax(addDays(parseDate(filter.to), 1))}`] : []),
  ];
  return `FILTER(ALL(${column}), ${conditions.join(' && ')})`;
}

/** The time series query: every period crossed with the members that have a value in the range. */
export function seriesDax(input: ChartInput, periods: readonly Period[], range: { from: string; to: string }): string {
  const time = input.time as NonNullable<ChartInput['time']>;
  const timeColumn = columnRef(time.column);
  // A period appears once even when two periods share it (29 February a year earlier is 28 February).
  const rowsOf = [...new Set(periods.map(p => `ROW("__start", ${dateDax(p.start)}, "__end", ${dateDax(p.end)})`))];
  const periodTable = rowsOf.length === 1 ? rowsOf[0] : `UNION(${rowsOf.join(', ')})`;
  const groups = input.groupBy ?? [];
  const filters = filterTables(input, range).map(filterTable);
  const values = input.measures.map(
    (name, index) =>
      `"${valueName(index)}", VAR __s = [__start] VAR __e = [__end] RETURN CALCULATE(${[
        measureRef(name),
        ...(input.filters ?? []).map(filter => `KEEPFILTERS(${filterTable(filter)})`),
        `FILTER(ALL(${timeColumn}), ${timeColumn} >= __s && ${timeColumn} < __e)`,
      ].join(', ')})`,
  );
  const lines = ['EVALUATE', `VAR __periods = ${periodTable}`];
  let base = '__periods';
  if (groups.length > 0) {
    // The members with a value anywhere in the range: SUMMARIZECOLUMNS keeps a row when any measure is not blank.
    const any = input.measures.map((name, index) => `"__a${index + 1}", ${measureRef(name)}`);
    lines.push(`VAR __groups = SUMMARIZECOLUMNS(${[...groups.map(columnRef), ...filters, ...any].join(', ')})`);
    base = 'CROSSJOIN(__periods, __groups)';
  }
  const notBlank = input.measures.map((_, index) => `NOT ISBLANK([${valueName(index)}])`).join(' || ');
  lines.push(`RETURN FILTER(ADDCOLUMNS(${base}, ${values.join(', ')}), ${notBlank})`);
  return lines.join('\n');
}

/** Subtotals per level and a grand total: SUMMARIZECOLUMNS with ROLLUPADDISSUBTOTAL. */
export function hierarchyDax(input: ChartInput, range: { from: string; to: string } | undefined): string {
  const groups = input.groupBy ?? [];
  const rollup = `ROLLUPADDISSUBTOTAL(${groups.map((group, index) => `${columnRef(group)}, "__s${index + 1}"`).join(', ')})`;
  const args = [
    rollup,
    ...filterTables(input, range).map(filterTable),
    ...input.measures.map((name, index) => `"${valueName(index)}", ${measureRef(name)}`),
  ];
  return `EVALUATE\nSUMMARIZECOLUMNS(${args.join(', ')})`;
}

/** Every member not in the top N, as one row. */
export function otherDax(input: ChartInput, range: { from: string; to: string } | undefined, top: readonly Cell[]): string {
  const column = columnRef((input.groupBy as ColumnRef[])[0] as ColumnRef);
  const known = top.filter(value => value !== null);
  const asDate = isDateMembers(known);
  const conditions = [
    ...(known.length > 0 ? [`NOT (${column} IN {${known.map(value => memberLiteral(value, asDate)).join(', ')}})`] : []),
    ...(top.includes(null) ? [`NOT ISBLANK(${column})`] : []),
  ];
  const rest = `KEEPFILTERS(FILTER(ALL(${column}), ${conditions.length > 0 ? conditions.join(' && ') : 'TRUE()'}))`;
  const filters = filterTables(input, range).map(filter => `KEEPFILTERS(${filterTable(filter)})`);
  const values = input.measures.map((name, index) => `"${valueName(index)}", CALCULATE(${[measureRef(name), ...filters, rest].join(', ')})`);
  return `EVALUATE\nROW(${values.join(', ')})`;
}

/** The measures for the given members of the one groupBy column only. */
export function membersDax(input: ChartInput, range: { from: string; to: string } | undefined, members: readonly Cell[]): string {
  const column = columnRef((input.groupBy as ColumnRef[])[0] as ColumnRef);
  const asDate = isDateMembers(members);
  const args = [
    column,
    ...filterTables(input, range).map(filterTable),
    `TREATAS({${members.map(value => memberLiteral(value, asDate)).join(', ')}}, ${column})`,
    ...input.measures.map((name, index) => `"${valueName(index)}", ${measureRef(name)}`),
  ];
  return `EVALUATE\nSUMMARIZECOLUMNS(${args.join(', ')})`;
}

// ---- Running the queries ----

async function execute(client: UpstreamClient, input: ChartInput, dax: string) {
  const answer = await client.executeQueries(`${datasetPath(input.workspaceId, input.datasetId)}/executeQueries`, {
    queries: [{ query: dax }],
    serializerSettings: { includeNulls: true },
  });
  return tableOf(answer, MAX_ROWS);
}

/** One row of the answer before the fields are added: its members, period, level and values. */
interface Entry {
  members: Cell[];
  period: number | null;
  level: number | null;
  other: boolean;
  values: Cell[];
}

const memberKey = (entry: Pick<Entry, 'members' | 'period' | 'level' | 'other'>) =>
  JSON.stringify([entry.members, entry.period, entry.level, entry.other]);

/** The index of a column in the answer: by its name, Table[Column] or [name]. */
function columnIndex(columns: readonly string[], name: string): number {
  return columns.indexOf(name);
}

function groupIndexes(columns: readonly string[], groups: readonly ColumnRef[]): number[] {
  return groups.map(group => columnIndex(columns, `${group.table}[${group.column}]`));
}

function valueIndexes(columns: readonly string[], count: number): number[] {
  return Array.from({ length: count }, (_, index) => columnIndex(columns, `[${valueName(index)}]`));
}

const pick = (row: readonly Cell[], index: number): Cell => (index >= 0 ? (row[index] ?? null) : null);

interface Fetched {
  entries: Entry[];
  dax: string[];
  truncated: boolean;
  otherRow: boolean;
}

async function fetchSeries(client: UpstreamClient, input: ChartInput, periods: readonly Period[], range: { from: string; to: string }): Promise<Fetched> {
  const dax = seriesDax(input, periods, range);
  const table = await execute(client, input, dax);
  const groups = input.groupBy ?? [];
  const gi = groupIndexes(table.columns, groups);
  const vi = valueIndexes(table.columns, input.measures.length);
  const si = columnIndex(table.columns, '[__start]');
  // One start can belong to two periods (a year earlier, 28 and 29 February both start on 28 February).
  const startIndex = new Map<string, number[]>();
  periods.forEach((p, index) => startIndex.set(isoDate(p.start), [...(startIndex.get(isoDate(p.start)) ?? []), index]));
  const entries: Entry[] = [];
  for (const row of table.rows) {
    const start = pick(row, si);
    for (const period of typeof start === 'string' ? (startIndex.get(start.slice(0, 10)) ?? []) : []) {
      entries.push({ members: gi.map(index => pick(row, index)), period, level: null, other: false, values: vi.map(index => pick(row, index)) });
    }
  }
  return { entries, dax: [dax], truncated: table.truncated, otherRow: false };
}

async function fetchFlat(client: UpstreamClient, input: ChartInput, range: { from: string; to: string } | undefined, topMembers?: Cell[]): Promise<Fetched> {
  const groups = input.groupBy ?? [];
  if (input.hierarchy) {
    const dax = hierarchyDax(input, range);
    const table = await execute(client, input, dax);
    const gi = groupIndexes(table.columns, groups);
    const vi = valueIndexes(table.columns, input.measures.length);
    const flags = groups.map((_, index) => columnIndex(table.columns, `[__s${index + 1}]`));
    const entries = table.rows.map(row => {
      // The level is the number of outer levels that are not a subtotal: 0 is the grand total.
      let level = 0;
      while (level < groups.length && pick(row, flags[level] as number) !== true) level += 1;
      return {
        members: gi.map((index, n) => (n < level ? pick(row, index) : null)),
        period: null,
        level,
        other: false,
        values: vi.map(index => pick(row, index)),
      };
    });
    return { entries, dax: [dax], truncated: table.truncated, otherRow: false };
  }
  // The comparison run of a top N reads only the members of the main run, written as values of their own type.
  const dax =
    topMembers !== undefined && topMembers.length > 0 && topMembers.every(value => value !== null)
      ? membersDax(input, range, topMembers)
      : summarizeDax({
          measures: input.measures,
          groupBy: groups,
          filters: filterTables(input, range),
          ...(topMembers === undefined && input.topN !== undefined ? { topN: input.topN } : {}),
          ...(input.orderBy !== undefined ? { orderBy: input.orderBy } : {}),
          ...(input.order !== undefined ? { order: input.order } : {}),
        });
  const queries = [dax];
  const table = await execute(client, input, dax);
  const gi = groupIndexes(table.columns, groups);
  const vi = valueIndexes(table.columns, input.measures.length);
  const entries: Entry[] = table.rows.map(row => ({
    members: gi.map(index => pick(row, index)),
    period: null,
    level: null,
    other: false,
    values: vi.map(index => pick(row, index)),
  }));
  let otherRow = false;
  if (input.topN !== undefined) {
    const top = topMembers ?? entries.map(entry => entry.members[0] ?? null);
    const other = otherDax(input, range, top);
    queries.push(other);
    const rest = await execute(client, input, other);
    const row = rest.rows[0];
    const values = valueIndexes(rest.columns, input.measures.length).map(index => (row ? pick(row, index) : null));
    if (values.some(value => value !== null)) {
      entries.push({ members: ['Other'], period: null, level: null, other: true, values });
      otherRow = true;
    }
  }
  return { entries, dax: queries, truncated: table.truncated, otherRow };
}

// ---- Shaping ----

function dataTypeOf(values: readonly Cell[]): Field['dataType'] {
  const present = values.filter(value => value !== null);
  if (present.length === 0) return 'empty';
  if (present.every(value => typeof value === 'number')) return 'number';
  if (present.every(value => typeof value === 'boolean')) return 'boolean';
  if (present.every(value => typeof value === 'string' && ISO_DATETIME.test(value))) {
    return present.every(value => (value as string).slice(11, 19) === '00:00:00') ? 'date' : 'datetime';
  }
  return 'string';
}

function uniqueName(name: string, taken: Set<string>): string {
  let candidate = name;
  for (let n = 2; taken.has(candidate); n += 1) candidate = `${name} (${n})`;
  taken.add(candidate);
  return candidate;
}

const numeric = (value: Cell): value is number => typeof value === 'number' && Number.isFinite(value);
const difference = (a: Cell, b: Cell): Cell => (numeric(a) && numeric(b) ? a - b : null);
const ratio = (a: Cell, b: Cell): Cell => (numeric(a) && numeric(b) && b !== 0 ? (a - b) / Math.abs(b) : null);

function check(input: ChartInput): void {
  const groups = input.groupBy ?? [];
  if (input.orderBy !== undefined && !input.measures.includes(input.orderBy)) throw new Error('orderBy must be one of measures.');
  if (input.versus !== undefined && !input.measures.includes(input.versus)) throw new Error('versus must be one of measures.');
  if (input.versus !== undefined && input.measures.length < 2) throw new Error('versus needs at least one other measure to compare with it.');
  if (input.compare && !input.time) throw new Error('compare needs time: the range to compare.');
  if (input.time && parseDate(input.time.from) > parseDate(input.time.to)) throw new Error('time.from must not be after time.to.');
  if (input.topN !== undefined && (groups.length !== 1 || input.time?.grain || input.hierarchy)) {
    throw new Error('topN needs exactly one groupBy column, and no time grain or hierarchy.');
  }
  if (input.hierarchy && (groups.length < 1 || input.time?.grain)) throw new Error('hierarchy needs groupBy columns and no time grain.');
  const time = input.time;
  if (time?.grain && groups.some(group => group.table === time.column.table && group.column === time.column.column)) {
    throw new Error('The time column cannot also be a groupBy column.');
  }
  for (const name of Object.keys(input.units ?? {})) {
    if (!input.measures.includes(name)) throw new Error('units must name measures from measures.');
  }
}

function suggestedViews(input: ChartInput, geo: Array<GeoKind | undefined>): string[] {
  const groups = input.groupBy ?? [];
  const views: string[] = [];
  if (input.time?.grain) {
    views.push(groups.length > 0 ? 'line chart, one line per member (or stacked area)' : 'line or column chart over time');
    if (input.compare) views.push('line chart with the comparison period as a second line');
  }
  if (geo.includes('country')) views.push('choropleth or heat map of countries (ISO3 codes for world and Europe maps)');
  if (geo.includes('latitude') && geo.includes('longitude')) views.push('point or heat map from latitude and longitude');
  if (geo.some(kind => kind === 'region' || kind === 'municipality' || kind === 'postal_code' || kind === 'city')) {
    views.push('map by region, municipality, city or postal code where the shapes are at hand; otherwise a sorted bar chart');
  }
  if (input.hierarchy) views.push('treemap or sunburst (levels and subtotals)');
  if (input.topN !== undefined) views.push(input.measures.length === 1 ? 'sorted bar chart, or donut with "Other"' : 'sorted bar chart');
  if (input.versus) views.push('bullet chart or bars with a target marker (versus)');
  if (input.compare && !input.time?.grain) views.push('bars with the comparison period side by side, or a change table');
  if (!input.time?.grain && !input.hierarchy && input.topN === undefined) {
    if (groups.length === 0) views.push('KPI tiles');
    else if (groups.length === 1 && views.length === 0) views.push('sorted bar chart');
    else if (groups.length === 2) views.push('heat map matrix, or grouped or stacked bars');
  }
  return views;
}

export async function chartData(client: UpstreamClient, input: ChartInput) {
  check(input);
  const groups = input.groupBy ?? [];
  const time = input.time;
  const range = time ? { from: time.from, to: time.to } : undefined;
  const grain = time?.grain;
  const periods = time && grain ? periodsOf(time.from, time.to, grain) : undefined;

  const main = periods && range ? await fetchSeries(client, input, periods, range) : await fetchFlat(client, input, range);
  const dax = [...main.dax];
  // Power BI returned more rows than are read (MAX_ROWS): rows can be missing anywhere, so nothing is filled in.
  let incomplete = main.truncated;

  // The comparison run: the same query, shifted.
  let compareInfo: { kind: CompareKind; from: string; to: string; complete: boolean } | null = null;
  let previous: Map<string, Cell[]> | undefined;
  if (input.compare && time && range) {
    const shifted = comparisonRange(time.from, time.to, input.compare, grain);
    compareInfo = { kind: input.compare, from: shifted.from, to: shifted.to, complete: true };
    const shiftedRange = { from: shifted.from, to: shifted.to };
    let fetched: Fetched;
    if (periods) {
      const stop = addDays(parseDate(shifted.to), 1);
      const shiftedPeriods = periods.map(p => {
        const end = shifted.end(p.end);
        return { label: shifted.start(p.label), start: shifted.start(p.start), end: end > stop ? stop : end };
      });
      fetched = await fetchSeries(client, input, shiftedPeriods, shiftedRange);
    } else {
      const top = input.topN !== undefined ? main.entries.filter(entry => !entry.other).map(entry => entry.members[0] ?? null) : undefined;
      fetched = await fetchFlat(client, input, shiftedRange, top);
    }
    dax.push(...fetched.dax);
    // A comparison answer Power BI cut short can lack members: their comparison is null without meaning "no value".
    if (fetched.truncated) {
      incomplete = true;
      compareInfo.complete = false;
    }
    previous = new Map(fetched.entries.map(entry => [memberKey(entry), entry.values]));
  }

  // A time series has every member in every period: empty periods are null. Only when the answer is whole and the
  // filled series fits in MAX_ROWS; otherwise the rows are given as Power BI returned them, and gapsFilled is false.
  let entries = main.entries;
  let gapsFilled = false;
  if (periods) {
    const byKey = new Map(entries.map(entry => [memberKey(entry), entry]));
    const members = new Map<string, Cell[]>();
    const totals = new Map<string, number>();
    for (const entry of entries) {
      const key = JSON.stringify(entry.members);
      members.set(key, entry.members);
      const first = entry.values[0];
      totals.set(key, (totals.get(key) ?? 0) + (numeric(first ?? null) ? (first as number) : 0));
    }
    if (members.size === 0 && groups.length === 0) members.set('[]', []);
    // Members with the largest total of the first measure first, so a legend reads from the largest.
    const ordered = [...members.entries()].sort((a, b) => (totals.get(b[0]) ?? 0) - (totals.get(a[0]) ?? 0));
    const rank = new Map(ordered.map(([key], index) => [key, index]));
    if (!incomplete && members.size * periods.length <= MAX_ROWS) {
      gapsFilled = true;
      entries = [];
      for (let period = 0; period < periods.length; period += 1) {
        for (const [, memberList] of ordered) {
          const key = memberKey({ members: memberList, period, level: null, other: false });
          entries.push(byKey.get(key) ?? { members: memberList, period, level: null, other: false, values: input.measures.map(() => null) });
        }
      }
    } else {
      const order = (entry: Entry) => rank.get(JSON.stringify(entry.members)) ?? 0;
      entries = [...entries].sort((a, b) => (a.period as number) - (b.period as number) || order(a) - order(b));
    }
  }

  // Fields.
  const taken = new Set<string>();
  const fields: Field[] = [];
  const columns: Array<(entry: Entry) => Cell> = [];
  if (periods && time) {
    fields.push({ name: uniqueName('Period', taken), role: 'time', dataType: 'date', source: `${time.column.table}[${time.column.column}]`, geo: null, unit: null });
    columns.push(entry => isoDate((periods[entry.period as number] as Period).label));
  }
  const geoKinds: Array<GeoKind | undefined> = [];
  groups.forEach((group, index) => {
    const values = entries.filter(entry => !entry.other).map(entry => entry.members[index] ?? null);
    const dataType = dataTypeOf(values);
    const geo = geoKindOf(group.column, values);
    geoKinds.push(geo);
    fields.push({ name: uniqueName(group.column, taken), role: 'dimension', dataType, source: `${group.table}[${group.column}]`, geo: geo ?? null, unit: null });
    columns.push(entry => {
      const value = entry.members[index] ?? null;
      return dataType === 'date' && typeof value === 'string' ? value.slice(0, 10) : value;
    });
    if (geo === 'country') {
      fields.push({ name: uniqueName(`${group.column} ISO2`, taken), role: 'geo_code', dataType: 'string', source: `${group.table}[${group.column}]`, geo: 'iso_alpha2', unit: null });
      columns.push(entry => (entry.other ? null : (countryOf(entry.members[index]) ?? null)?.alpha2 ?? null));
      fields.push({ name: uniqueName(`${group.column} ISO3`, taken), role: 'geo_code', dataType: 'string', source: `${group.table}[${group.column}]`, geo: 'iso_alpha3', unit: null });
      columns.push(entry => (entry.other ? null : (countryOf(entry.members[index]) ?? null)?.alpha3 ?? null));
    }
  });
  if (input.hierarchy) {
    fields.push({ name: uniqueName('Level', taken), role: 'level', dataType: 'number', source: null, geo: null, unit: null });
    columns.push(entry => entry.level);
  }
  const unitOf = (name: string) => input.units?.[name] ?? null;
  input.measures.forEach((name, index) => {
    fields.push({ name: uniqueName(name, taken), role: 'measure', dataType: dataTypeOf(entries.map(entry => entry.values[index] ?? null)), source: name, geo: null, unit: unitOf(name) });
    columns.push(entry => entry.values[index] ?? null);
  });
  if (previous) {
    const label = input.compare === 'previous_year' ? 'previous year' : 'previous period';
    const before = (entry: Entry, index: number): Cell => previous.get(memberKey(entry))?.[index] ?? null;
    input.measures.forEach((name, index) => {
      fields.push({ name: uniqueName(`${name} (${label})`, taken), role: 'comparison', dataType: 'number', source: name, geo: null, unit: unitOf(name) });
      columns.push(entry => before(entry, index));
      fields.push({ name: uniqueName(`${name} change`, taken), role: 'change', dataType: 'number', source: name, geo: null, unit: unitOf(name) });
      columns.push(entry => difference(entry.values[index] ?? null, before(entry, index)));
      fields.push({ name: uniqueName(`${name} change ratio`, taken), role: 'change_ratio', dataType: 'number', source: name, geo: null, unit: 'ratio' });
      columns.push(entry => ratio(entry.values[index] ?? null, before(entry, index)));
    });
  }
  if (input.versus !== undefined) {
    const versus = input.versus;
    const vi = input.measures.indexOf(versus);
    input.measures.forEach((name, index) => {
      if (index === vi) return;
      fields.push({ name: uniqueName(`${name} vs ${versus}`, taken), role: 'versus_difference', dataType: 'number', source: name, geo: null, unit: unitOf(name) });
      columns.push(entry => difference(entry.values[index] ?? null, entry.values[vi] ?? null));
      fields.push({ name: uniqueName(`${name} vs ${versus} ratio`, taken), role: 'versus_ratio', dataType: 'number', source: name, geo: null, unit: 'ratio' });
      columns.push(entry => ratio(entry.values[index] ?? null, entry.values[vi] ?? null));
    });
  }

  const maxRows = input.maxRows ?? DEFAULT_MAX_ROWS;
  // Only the rows that are returned are built.
  const rowsOut = entries.slice(0, maxRows).map(entry => columns.map(column => column(entry)));
  const notes: string[] = [];
  if (incomplete) notes.push(INCOMPLETE_NOTE);
  if (periods && gapsFilled) notes.push('Every member has a row in every period; null means no value in that period.');
  if (periods && !gapsFilled && !incomplete) {
    notes.push(`Empty periods are left out: every member in every period would be more than ${MAX_ROWS} rows. Use fewer members (filters), a coarser grain or a shorter range.`);
  }
  if (main.otherRow) notes.push('The last row is "Other": every member not in the top N, computed by Power BI.');
  if (input.hierarchy) notes.push('Level 0 is the grand total; on a subtotal row the inner dimensions are null.');
  if (previous) notes.push('change_ratio and versus_ratio are fractions: 0.12 is +12 %.');
  if (geoKinds.includes('country')) notes.push('ISO codes are given only for an exact match of a country name or code; otherwise null.');
  if (entries.length > maxRows) notes.push('Not every row is given: aggregate more (a coarser grain, fewer dimensions or topN).');

  const first = periods?.[0];
  const last = periods?.[periods.length - 1];
  return {
    fields,
    rows: rowsOut,
    rowCount: entries.length,
    truncated: incomplete || entries.length > maxRows,
    incomplete,
    time: time
      ? {
          field: periods ? (fields[0] as Field).name : null,
          source: `${time.column.table}[${time.column.column}]`,
          from: time.from,
          to: time.to,
          grain: grain ?? null,
          periods: periods ? periods.length : null,
          gapsFilled,
          partialFirst: first ? first.start.getTime() !== first.label.getTime() : false,
          partialLast: last && grain ? last.end.getTime() !== addGrains(last.label, grain, 1).getTime() : false,
        }
      : null,
    compare: compareInfo,
    topN: input.topN !== undefined ? { n: input.topN, otherRow: main.otherRow } : null,
    hierarchy: input.hierarchy ? fields.filter(field => field.role === 'dimension').map(field => field.name) : null,
    suggestedViews: suggestedViews(input, geoKinds),
    notes,
    dax,
  };
}
