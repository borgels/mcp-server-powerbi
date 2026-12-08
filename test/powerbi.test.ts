// Power BI's own tools against a stubbed REST API: the paths, the fixed forms, the DAX built from names and the limits.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { columnRef, daxErrorOfText, measureRef, QUERY_NOT_ACCEPTED, stringLiteral, summarizeDax } from '../src/powerbi/dax.js';
import { classifyDaxError } from '../src/errors.js';
import { BASE, gateway, stubFetch, texts } from './helpers.js';
import { createPowerbiGateway, type GatewayJsonObject } from '../src/gateway.js';

const originalEnv = { ...process.env };

beforeEach(() => {
  for (const name of Object.keys(process.env)) {
    if (name.startsWith('POWERBI_')) delete process.env[name];
  }
});

afterEach(() => {
  process.env = { ...originalEnv };
});

const W = '11111111-2222-4333-8444-555555555555';
const D = '66666666-7777-4888-9999-000000000000';
const R = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';

const rows = (list: Array<Record<string, unknown>>) => ({ results: [{ tables: [{ rows: list }] }] });

/** The JSON body of the n-th call made through a stubbed fetch. */
function bodyOf(fetchImpl: ReturnType<typeof stubFetch>, index = 0): Record<string, unknown> {
  return JSON.parse(String((fetchImpl.mock.calls[index]?.[1] as RequestInit | undefined)?.body ?? 'null')) as Record<string, unknown>;
}

describe('kinds of DAX errors', () => {
  const detail = (value: string) => ({ error: { code: 'DatasetExecuteQueriesError', 'pbi.error': { details: [{ code: 'DetailsMessage', detail: { type: 1, value } }] } } });

  it('tells syntax, unknown names and timeouts apart, and leaves the rest as other', () => {
    const cases: Array<[string, string, number?]> = [
      ["Query (1, 12) The syntax for ')' is incorrect. (EVALUATE x)", 'syntax'],
      ["Query (1, 30) Column 'Region' in table 'Customer' cannot be found or may not be used in this expression.", 'unknown_name'],
      ["The column 'Region' specified in the 'SUMMARIZECOLUMNS' function was not found in the input table.", 'unknown_name'],
      ["Query (1, 8) Failed to resolve name 'Sales2'. It is not a valid table, variable, or function name.", 'unknown_name'],
      ["Query (1, 12) Cannot convert value 'abc' of type Text to type Number.", 'other'],
      ['Query (2, 5) The expression refers to multiple columns. Multiple columns cannot be converted to a scalar value.', 'other'],
      ['Query (1, 20) Too many arguments were passed to the SUM function. The maximum argument count for the function is 1.', 'other'],
      ['Query (1, 30) A circular dependency was detected: x.', 'other'],
      ['The query exceeded the time limit.', 'timeout'],
      ['anything', 'timeout', 504],
    ];
    for (const [text, kind, status] of cases) expect(classifyDaxError(detail(text), status), text).toBe(kind);
  });

  it('is not led by the names of the model', () => {
    expect(classifyDaxError(detail("Query (1, 30) Column 'Timeout Minutes' in table 'Calls' cannot be found."))).toBe('unknown_name');
    expect(classifyDaxError(detail("A single value for column 'Unexpected Costs' in table 'Sales' cannot be determined."))).toBe('other');
    expect(classifyDaxError(detail('Query (1, 1) The value of [Syntax Error Count] is not numeric.'))).toBe('other');
  });
});

describe('the DAX check before a model change', () => {
  it('can be turned off by the environment, and by a host policy, which ignores the environment', async () => {
    const { daxCheckSkipped, resolveInstancePolicy, runInCallScope, validatePolicyConfig } = await import('../src/powerbi/policy.js');
    expect(daxCheckSkipped()).toBe(false);
    process.env.POWERBI_SKIP_DAX_CHECK = 'true';
    expect(daxCheckSkipped()).toBe(true);
    const hosted = resolveInstancePolicy({ enableWrites: true }, ['powerbi_change_model']);
    expect(runInCallScope({ policy: hosted }, () => daxCheckSkipped())).toBe(false);
    process.env.POWERBI_SKIP_DAX_CHECK = 'maybe';
    expect(() => validatePolicyConfig(['powerbi_change_model'])).toThrow();
    expect(() => resolveInstancePolicy({ skipDaxCheck: 'yes' as unknown as boolean }, [])).toThrow('skipDaxCheck must be a boolean');
  });
});

describe('DAX built from names', () => {
  it('quotes table, column and measure names and string values, so no name can end the quote', () => {
    expect(columnRef({ table: "Sales 'EU'", column: 'Amount]x' })).toBe("'Sales ''EU'''[Amount]]x]");
    expect(measureRef('Margin]) , EVALUATE x')).toBe('[Margin]]) , EVALUATE x]');
    expect(stringLiteral('Ab "cd"')).toBe('"Ab ""cd"""');
  });

  it('builds SUMMARIZECOLUMNS with filters, internal value names and TOPN', () => {
    const dax = summarizeDax({
      measures: ['Sales Amount', 'Gross Margin'],
      groupBy: [{ table: 'Date', column: 'Month' }, { table: 'Customer', column: 'Chain' }],
      filters: [
        { column: { table: 'Product', column: 'Name' }, values: ['Strawberry jam', 'Shots "Ginger"', 5, true] },
        { column: { table: 'Date', column: 'Date' }, from: '2026-10-01', to: '2026-12-31' },
      ],
      topN: 20,
      orderBy: 'Gross Margin',
      order: 'asc',
    });
    expect(dax).toBe(
      'EVALUATE\nTOPN(20, SUMMARIZECOLUMNS(' +
        "'Date'[Month], 'Customer'[Chain], " +
        'TREATAS({"Strawberry jam", "Shots ""Ginger""", 5, TRUE()}, \'Product\'[Name]), ' +
        "FILTER(ALL('Date'[Date]), 'Date'[Date] >= DATE(2026, 10, 1) && 'Date'[Date] < DATE(2026, 12, 31) + 1), " +
        '"__v1", [Sales Amount], "__v2", [Gross Margin]), [__v2], ASC)\nORDER BY [__v2] ASC',
    );
  });

  it('sorts in the DAX itself without topN when an order is asked for, and not at all without one', () => {
    expect(summarizeDax({ measures: ['Sales'], groupBy: [{ table: 'S', column: 'Store' }], order: 'asc' })).toBe(
      "EVALUATE\nSUMMARIZECOLUMNS('S'[Store], \"__v1\", [Sales])\nORDER BY [__v1] ASC",
    );
    expect(summarizeDax({ measures: ['Sales', 'Margin'], orderBy: 'Margin' })).toBe(
      'EVALUATE\nSUMMARIZECOLUMNS("__v1", [Sales], "__v2", [Margin])\nORDER BY [__v2] DESC',
    );
    expect(summarizeDax({ measures: ['Sales'] })).toBe('EVALUATE\nSUMMARIZECOLUMNS("__v1", [Sales])');
  });

  it('refuses an orderBy that is not one of the measures, control characters and impossible dates', async () => {
    const { gw, fetchImpl } = gateway();
    const bad: GatewayJsonObject[] = [
      { datasetId: D, measures: ['Sales'], orderBy: 'Other' },
      { datasetId: D, measures: ['Sales\n) EVALUATE'] },
      { datasetId: D, measures: ['Sales'], filters: [{ column: { table: 'Date', column: 'Date' }, from: '2026-02-30' }] },
      { datasetId: D, measures: ['Sales'], filters: [{ column: { table: 'Date', column: 'Date' } }] },
      { datasetId: D, measures: ['Sales'], filters: [{ column: { table: 'P', column: 'Q' }, values: [1e300] }] },
      { datasetId: D, measures: [] },
    ];
    for (const input of bad) {
      expect((await gw.callTool('summarize', input)).isError, JSON.stringify(input)).toBe(true);
    }
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('runs the summary, names the value columns after the measures and sorts by the measure', async () => {
    const { gw, fetchImpl } = gateway({
      [`POST ${BASE}/groups/${W}/datasets/${D}/executeQueries`]: {
        body: rows([
          { 'Customer[Chain]': 'Chain B', '[__v1]': 100 },
          { 'Customer[Chain]': 'Chain A', '[__v1]': 300 },
          { 'Customer[Chain]': 'Chain C', '[__v1]': null },
        ]),
      },
    });
    const result = await gw.callTool('summarize', {
      workspaceId: W,
      datasetId: D,
      measures: ['Sales Amount'],
      groupBy: [{ table: 'Customer', column: 'Chain' }],
      topN: 3,
    });
    expect(result.isError, result.content[0]?.text).toBeUndefined();
    expect(result.structuredContent).toMatchObject({
      columns: ['Customer[Chain]', 'Sales Amount'],
      rows: [
        ['Chain A', 300],
        ['Chain B', 100],
        ['Chain C', null],
      ],
      rowCount: 3,
      truncated: false,
    });
    expect((result.structuredContent as { dax: string }).dax).toContain('TOPN(3,');
    expect(bodyOf(fetchImpl)).toEqual({
      queries: [{ query: (result.structuredContent as { dax: string }).dax }],
      serializerSettings: { includeNulls: true },
    });
  });
});

describe('powerbi_query', () => {
  it('sends one DAX query to My workspace or a workspace and gives columns and rows, cut at maxRows', async () => {
    const many = Array.from({ length: 7 }, (_, i) => ({ 'Sales[Region]': `R${i}`, '[Total]': i }));
    const { gw, fetchImpl } = gateway({ [`POST ${BASE}/datasets/${D}/executeQueries`]: { body: rows(many) } });
    const result = await gw.callTool('query', { datasetId: D, query: 'EVALUATE Sales', maxRows: 5 });
    expect(result.structuredContent).toMatchObject({ columns: ['Sales[Region]', '[Total]'], rowCount: 7, truncated: true });
    expect((result.structuredContent as { rows: unknown[] }).rows).toHaveLength(5);
    expect(bodyOf(fetchImpl)).toMatchObject({ queries: [{ query: 'EVALUATE Sales' }] });
  });

  it('gives our own text when Power BI reports an error inside a successful answer, never its message', async () => {
    const { gw } = gateway({
      [`POST ${BASE}/datasets/${D}/executeQueries`]: {
        body: { results: [{ error: { code: 'DatasetExecuteQueriesError', message: 'Vendor says: column Secret not found' } }] },
      },
    });
    const result = await gw.callTool('query', { datasetId: D, query: 'EVALUATE x' });
    expect(result.isError).toBe(true);
    expect(result.content[0]?.text).toBe(`${QUERY_NOT_ACCEPTED} (DAX error: other)`);
    expect(JSON.stringify(result)).not.toContain('Vendor');
  });

  it('names the kind of DAX error Power BI reports, in our own words', async () => {
    const cases: Array<[unknown, number, string]> = [
      [{ error: { code: 'DatasetExecuteQueriesError', 'pbi.error': { details: [{ code: 'DetailsMessage', detail: { value: "Query (1, 12) The syntax for 'Secret' is incorrect." } }] } } }, 400, 'syntax'],
      [{ error: { 'pbi.error': { details: [{ detail: { value: "Column 'Secret' in table 'Hidden' cannot be found or may not be used in this expression." } }] } } }, 400, 'unknown name'],
      [{ error: { 'pbi.error': { details: [{ detail: { value: 'The query exceeded the time limit.' } }] } } }, 400, 'timeout'],
      [{ error: { message: 'Something about Secret' } }, 400, 'other'],
    ];
    for (const [body, status, kind] of cases) {
      const { gw } = gateway({ [`POST ${BASE}/datasets/${D}/executeQueries`]: { status, body } });
      const result = await gw.callTool('query', { datasetId: D, query: 'EVALUATE x' });
      expect(result.isError).toBe(true);
      const text = String(result.content[0]?.text);
      expect(text).toContain(`(DAX error: ${kind})`);
      expect(daxErrorOfText(text)).toBe(kind.replace(' ', '_'));
      expect(text).not.toContain('Secret');
      expect(result.failure).toEqual({ httpStatus: status });
    }
    const inBody = gateway({ [`POST ${BASE}/datasets/${D}/executeQueries`]: { body: { results: [{ error: { message: "Failed to resolve name 'Secret'." } }] } } });
    const result = await inBody.gw.callTool('query', { datasetId: D, query: 'EVALUATE x' });
    expect(String(result.content[0]?.text)).toContain('(DAX error: unknown name)');
  });

  it('explains a refusal by status: Build permission and the tenant setting on 403', async () => {
    const { gw } = gateway({ [`POST ${BASE}/datasets/${D}/executeQueries`]: { status: 403, body: { error: { message: 'Vendor' } } } });
    const result = await gw.callTool('query', { datasetId: D, query: 'EVALUATE x' });
    expect(result.isError).toBe(true);
    expect(result.content[0]?.text).toMatch(/HTTP 403.*Build permission/);
    expect(result.failure).toEqual({ httpStatus: 403 });
  });

  it('is published as broad: it can read anything in a model', async () => {
    const { powerbiToolCatalog } = await import('../src/gateway.js');
    expect(powerbiToolCatalog.filter(entry => entry.broad).map(entry => entry.name)).toEqual(['query']);
  });
});

describe('powerbi_model_columns', () => {
  const columnStats = rows([
    { '[Table Name]': 'Sales', '[Column Name]': 'RowNumber-2662979B-1795-4F74-8F37-6A1BA8059B61', '[Min]': 1 },
    { '[Table Name]': 'Sales', '[Column Name]': 'Amount', '[Min]': 1 },
    { '[Table Name]': 'Sales', '[Column Name]': 'Region', '[Min]': 'A' },
    { '[Table Name]': 'Date', '[Column Name]': 'Date', '[Min]': '2020-01-01' },
  ]);

  /** A gateway whose DAX queries are answered by the query text. */
  function byQuery(answers: Record<string, () => Response>) {
    const fetchImpl = vi.fn(async (_input: string | URL | Request, init?: RequestInit) => {
      const query = (JSON.parse(String(init?.body)) as { queries: Array<{ query: string }> }).queries[0]!.query;
      const answer = answers[query];
      return answer ? answer() : Response.json({ message: 'no stub' }, { status: 404 });
    });
    const gw = createPowerbiGateway({ accessToken: 'tttt-gggg-wwww-vvvv-1', baseUrl: BASE, fetchImpl: fetchImpl as unknown as typeof fetch });
    return { gw, fetchImpl };
  }

  it('groups COLUMNSTATISTICS by table, leaves out the row number columns, and adds measures and relationships from INFO.VIEW', async () => {
    const { gw, fetchImpl } = byQuery({
      'EVALUATE COLUMNSTATISTICS()': () => Response.json(columnStats),
      'EVALUATE INFO.VIEW.MEASURES()': () =>
        Response.json(
          rows([
            { '[ID]': 1, '[Name]': 'Revenue', '[Table]': 'Sales', '[Expression]': 'SUM(Sales[Amount])', '[FormatString]': '#,##0', '[DisplayFolder]': '', '[Description]': 'Net sales', '[IsHidden]': false },
            { '[ID]': 2, '[Name]': 'Helper', '[Table]': 'Sales', '[Expression]': '1', '[IsHidden]': true },
          ]),
        ),
      'EVALUATE INFO.VIEW.RELATIONSHIPS()': () =>
        Response.json(rows([{ '[Name]': 'r1', '[FromTable]': 'Sales', '[FromColumn]': 'OrderDate', '[ToTable]': 'Date', '[ToColumn]': 'Date', '[IsActive]': true, '[FromCardinality]': 'Many', '[ToCardinality]': 'One', '[CrossFilteringBehavior]': 'OneDirection' }])),
    });
    const result = await gw.callTool('model_columns', { datasetId: D });
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    expect(result.structuredContent).toEqual({
      tables: [
        {
          name: 'Sales',
          columns: ['Amount', 'Region'],
          measures: [
            { name: 'Revenue', expression: 'SUM(Sales[Amount])', formatString: '#,##0', displayFolder: null, description: 'Net sales', isHidden: false },
            { name: 'Helper', expression: '1', formatString: null, displayFolder: null, description: null, isHidden: true },
          ],
        },
        { name: 'Date', columns: ['Date'], measures: [] },
      ],
      relationships: [{ fromTable: 'Sales', fromColumn: 'OrderDate', fromCardinality: 'Many', toTable: 'Date', toColumn: 'Date', toCardinality: 'One', crossFilteringBehavior: 'OneDirection', isActive: true }],
      measuresListed: true,
      relationshipsListed: true,
    });
    expect(fetchImpl).toHaveBeenCalledTimes(3);
  });

  it('still lists tables and columns when Power BI does not offer INFO.VIEW, but not when access is refused', async () => {
    const notOffered = byQuery({
      'EVALUATE COLUMNSTATISTICS()': () => Response.json(columnStats),
      'EVALUATE INFO.VIEW.MEASURES()': () => Response.json({ error: { 'pbi.error': { details: [{ detail: { value: "Failed to resolve name 'INFO.VIEW.MEASURES'." } }] } } }, { status: 400 }),
      // Refused inside a 200 answer, as Execute Queries does for some errors.
      'EVALUATE INFO.VIEW.RELATIONSHIPS()': () => Response.json({ results: [{ error: { code: 'DatasetExecuteQueriesError', 'pbi.error': { details: [{ detail: { value: 'Query (1, 10) Failed to resolve name.' } }] } } }] }),
    });
    const result = await notOffered.gw.callTool('model_columns', { datasetId: D });
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    expect(result.structuredContent).toMatchObject({ measuresListed: false, relationshipsListed: false, relationships: [], tables: [{ name: 'Sales', measures: [] }, { name: 'Date' }] });

    const forbidden = byQuery({
      'EVALUATE COLUMNSTATISTICS()': () => Response.json(columnStats),
      'EVALUATE INFO.VIEW.MEASURES()': () => new Response(null, { status: 403 }),
      'EVALUATE INFO.VIEW.RELATIONSHIPS()': () => Response.json(rows([])),
    });
    expect((await forbidden.gw.callTool('model_columns', { datasetId: D })).isError).toBe(true);
  });

  it('keeps the measures when only the relationships are refused, and gives a reader no DAX', async () => {
    const { gw } = byQuery({
      'EVALUATE COLUMNSTATISTICS()': () => Response.json(columnStats),
      'EVALUATE INFO.VIEW.MEASURES()': () => Response.json(rows([{ '[Name]': 'Revenue', '[Table]': 'Sales', '[Expression]': '', '[IsHidden]': false }])),
      'EVALUATE INFO.VIEW.RELATIONSHIPS()': () => Response.json({ error: { message: 'not accepted' } }, { status: 400 }),
    });
    const result = await gw.callTool('model_columns', { datasetId: D });
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    expect(result.structuredContent).toMatchObject({
      measuresListed: true,
      relationshipsListed: false,
      tables: [{ name: 'Sales', measures: [{ name: 'Revenue', expression: null }] }, { name: 'Date', measures: [] }],
    });
  });
});
describe('workspaces, reports and models', () => {
  it('lists workspaces, filtered by name', async () => {
    const { gw } = gateway({
      [`GET ${BASE}/groups`]: {
        body: { value: [{ id: W, name: 'Sales Nordic', type: 'Workspace', isReadOnly: false, isOnDedicatedCapacity: true }, { id: 'w2', name: 'Finance' }] },
      },
    });
    const result = await gw.callTool('list_workspaces', { nameContains: 'sales' });
    expect(result.structuredContent).toEqual({
      workspaces: [{ id: W, name: 'Sales Nordic', type: 'Workspace', isReadOnly: false, isOnDedicatedCapacity: true }],
      count: 1,
      complete: true,
    });
  });

  it('says the list of workspaces is not complete when Power BI gives a full page, and find is then not complete', async () => {
    const full = Array.from({ length: 5000 }, (_, i) => ({ id: `w${i}`, name: i === 0 ? 'Sales' : `Other ${i}` }));
    const { gw } = gateway({
      [`GET ${BASE}/groups`]: { body: { value: full } },
      [`GET ${BASE}/reports`]: { body: { value: [] } },
      [`GET ${BASE}/datasets`]: { body: { value: [] } },
      [`GET ${BASE}/groups/w0/reports`]: { body: { value: [] } },
      [`GET ${BASE}/groups/w0/datasets`]: { body: { value: [] } },
    });
    const list = await gw.callTool('list_workspaces', { nameContains: 'sales' });
    expect(list.structuredContent).toMatchObject({ count: 1, complete: false });
    const found = await gw.callTool('find', { name: 'x', workspaceNameContains: 'sales' });
    expect(found.structuredContent).toMatchObject({ workspacesTotal: 1, workspacesSearched: 1, complete: false });
  });

  it('reads reports of My workspace without a workspace id, and of a workspace with one', async () => {
    const report = { id: R, name: 'Sales overview', datasetId: D, webUrl: 'https://app.powerbi.com/x', reportType: 'PowerBIReport' };
    const { gw } = gateway({
      [`GET ${BASE}/reports`]: { body: { value: [report] } },
      [`GET ${BASE}/groups/${W}/reports`]: { body: { value: [report] } },
    });
    const mine = await gw.callTool('list_reports', {});
    const theirs = await gw.callTool('list_reports', { workspaceId: W });
    expect((mine.structuredContent as { reports: Array<{ workspaceId: unknown }> }).reports[0]?.workspaceId).toBeNull();
    expect((theirs.structuredContent as { reports: Array<{ workspaceId: unknown; datasetId: unknown }> }).reports[0]).toMatchObject({
      workspaceId: W,
      datasetId: D,
    });
  });

  it('lists report pages in their order', async () => {
    const { gw } = gateway({
      [`GET ${BASE}/groups/${W}/reports/${R}/pages`]: {
        body: { value: [{ name: 'p2', displayName: 'Customers', order: 1 }, { name: 'p1', displayName: 'Overview', order: 0 }] },
      },
    });
    const result = await gw.callTool('report_pages', { workspaceId: W, reportId: R });
    expect(result.structuredContent).toEqual({
      reportId: R,
      pages: [
        { name: 'p1', displayName: 'Overview', order: 0 },
        { name: 'p2', displayName: 'Customers', order: 1 },
      ],
    });
  });

  it('says when a model has row-level security', async () => {
    const { gw } = gateway({
      [`GET ${BASE}/groups/${W}/datasets`]: { body: { value: [{ id: D, name: 'Sales', isEffectiveIdentityRequired: true, isRefreshable: true }] } },
    });
    const result = await gw.callTool('list_datasets', { workspaceId: W });
    expect((result.structuredContent as { datasets: Array<Record<string, unknown>> }).datasets[0]).toMatchObject({
      id: D,
      hasRowLevelSecurity: true,
      isRefreshable: true,
      workspaceId: W,
    });
  });

  it('refuses ids that are not one safe path segment', async () => {
    const { gw, fetchImpl } = gateway();
    for (const datasetId of ['..', 'a/b', 'a%2Fb', 'a?b', '']) {
      expect((await gw.callTool('get_dataset', { datasetId })).isError, datasetId).toBe(true);
    }
    expect(fetchImpl).not.toHaveBeenCalled();
  });
});

describe('powerbi_find', () => {
  it('searches My workspace and the workspaces up to the limit, counts failures and says whether it is complete', async () => {
    const fetchImpl = stubFetch({
      [`GET ${BASE}/groups`]: { body: { value: [{ id: 'w1', name: 'Sales' }, { id: 'w2', name: 'Locked' }, { id: 'w3', name: 'Later' }] } },
      [`GET ${BASE}/reports`]: { body: { value: [{ id: 'r0', name: 'My sales draft' }] } },
      [`GET ${BASE}/datasets`]: { body: { value: [] } },
      [`GET ${BASE}/groups/w1/reports`]: { body: { value: [{ id: 'r1', name: 'Sales overview', datasetId: 'd1' }, { id: 'r2', name: 'Stock' }] } },
      [`GET ${BASE}/groups/w1/datasets`]: { body: { value: [{ id: 'd1', name: 'Sales model' }] } },
      [`GET ${BASE}/groups/w2/reports`]: { status: 403, body: {} },
      [`GET ${BASE}/groups/w2/datasets`]: { status: 403, body: {} },
    });
    const gw = createPowerbiGateway({ accessToken: 'tttt-gggg-wwww-vvvv-1', fetchImpl: fetchImpl as unknown as typeof fetch });
    const result = await gw.callTool('find', { name: 'SALES', maxWorkspaces: 2 });
    expect(result.structuredContent).toMatchObject({
      workspacesTotal: 3,
      workspacesSearched: 2,
      workspacesFailed: 1,
      complete: false,
    });
    const matches = (result.structuredContent as { matches: Array<Record<string, unknown>> }).matches;
    expect(matches.map(match => [match.kind, match.id, match.workspaceName])).toEqual([
      ['report', 'r0', 'My workspace'],
      ['report', 'r1', 'Sales'],
      ['dataset', 'd1', 'Sales'],
    ]);
    // The third workspace was beyond the limit: never asked.
    expect(fetchImpl.mock.calls.map(call => String(call[0]))).not.toContain(`${BASE}/groups/w3/reports`);
  });
});

describe('refreshes', () => {
  it('maps the refresh history, with the reason of a failed refresh as data', async () => {
    const { gw, fetchImpl } = gateway({
      [`GET ${BASE}/groups/${W}/datasets/${D}/refreshes`]: {
        body: {
          value: [
            { requestId: 'q1', refreshType: 'Scheduled', status: 'Failed', startTime: '2026-12-03T02:00:00Z', endTime: '2026-12-03T02:04:00Z', serviceExceptionJson: '{"errorCode":"ModelRefreshFailed"}' },
            { requestId: 'q0', refreshType: 'Scheduled', status: 'Completed', startTime: '2026-12-02T02:00:00Z', endTime: '2026-12-02T02:03:00Z' },
          ],
        },
      },
    });
    const result = await gw.callTool('refresh_history', { workspaceId: W, datasetId: D, top: 2 });
    expect(result.structuredContent).toEqual({
      datasetId: D,
      refreshes: [
        { requestId: 'q1', refreshType: 'Scheduled', status: 'Failed', startTime: '2026-12-03T02:00:00Z', endTime: '2026-12-03T02:04:00Z', failed: true, failureDetails: '{"errorCode":"ModelRefreshFailed"}' },
        { requestId: 'q0', refreshType: 'Scheduled', status: 'Completed', startTime: '2026-12-02T02:00:00Z', endTime: '2026-12-02T02:03:00Z', failed: false, failureDetails: null },
      ],
    });
    expect(String(fetchImpl.mock.calls[0]?.[0])).toContain('%24top=2');
  });

  it('reads the refresh schedule', async () => {
    const { gw } = gateway({
      [`GET ${BASE}/datasets/${D}/refreshSchedule`]: {
        body: { days: ['Monday', 'Friday'], times: ['02:00'], enabled: true, localTimeZoneId: 'Romance Standard Time', notifyOption: 'MailOnFailure' },
      },
    });
    const result = await gw.callTool('refresh_schedule', { datasetId: D });
    expect(result.structuredContent).toEqual({
      datasetId: D,
      enabled: true,
      days: ['Monday', 'Friday'],
      times: ['02:00'],
      timeZone: 'Romance Standard Time',
    });
  });

  it('starts a refresh without a mail and gives the request id only when it is a GUID', async () => {
    const GUID = '5D2C6A8E-1B3F-4C5D-9E7F-0A1B2C3D4E5F';
    for (const [headers, expected] of [
      [{ requestid: GUID }, GUID.toLowerCase()],
      [{ location: `${BASE}/datasets/${D}/refreshes/${GUID}` }, GUID.toLowerCase()],
      [{ requestid: 'Jane Doe' }, null],
    ] as Array<[Record<string, string>, string | null]>) {
      const fetchImpl = vi.fn(async () => new Response(null, { status: 202, headers }));
      const gw = createPowerbiGateway({
        accessToken: 'tttt-gggg-wwww-vvvv-1',
        fetchImpl: fetchImpl as unknown as typeof fetch,
        policy: { enableWrites: true },
      });
      const result = await gw.callTool('refresh_dataset', { workspaceId: W, datasetId: D });
      expect(result.isError, result.content[0]?.text).toBeUndefined();
      expect(result.structuredContent).toEqual({ datasetId: D, accepted: true, requestId: expected });
      const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
      expect(url).toBe(`https://api.powerbi.com/v1.0/myorg/groups/${W}/datasets/${D}/refreshes`);
      expect(init.method).toBe('POST');
      expect(JSON.parse(String(init.body))).toEqual({ notifyOption: 'NoNotification' });
    }
  });

  it('is a write the host must enable, and is never retried', async () => {
    const fetchImpl = vi.fn(async () => new Response(null, { status: 429, headers: { 'retry-after': '1' } }));
    const off = createPowerbiGateway({ accessToken: 'tttt-gggg-wwww-vvvv-1', fetchImpl: fetchImpl as unknown as typeof fetch, policy: {} });
    expect((await off.callTool('refresh_dataset', { datasetId: D })).isError).toBe(true);
    expect(fetchImpl).not.toHaveBeenCalled();
    const on = createPowerbiGateway({
      accessToken: 'tttt-gggg-wwww-vvvv-1',
      fetchImpl: fetchImpl as unknown as typeof fetch,
      policy: { enableWrites: true },
    });
    const result = await on.callTool('refresh_dataset', { datasetId: D });
    expect(result.isError).toBe(true);
    expect(result.content[0]?.text).toMatch(/HTTP 429.*daily limit/);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });
});
