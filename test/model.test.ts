import { describe, expect, it, vi } from 'vitest';
import { createPowerbiGateway, powerbiToolCatalog } from '../src/gateway.js';
import { PowerbiClient, readOnlyClient } from '../src/powerbi/client.js';
import { BASE, texts } from './helpers.js';
import { definitionAnswer, FABRIC, sampleBim, sentDefinition } from './model-fixture.js';

const MODEL = `${FABRIC}/workspaces/w1/semanticModels/d1`;
const QUERIES = `${BASE}/groups/w1/datasets/d1/executeQueries`;

type Handler = (url: string, init: RequestInit) => Response | Promise<Response>;

const ok = () => Response.json({ results: [{ tables: [{ rows: [{ '[c0]': 1 }] }] }] });

/** A fetch that answers by "METHOD URL-without-query", with defaults for the definition and DAX queries. */
function router(overrides: Record<string, Handler> = {}, bim = sampleBim()) {
  return vi.fn(async (input: string | URL, init: RequestInit = {}) => {
    const url = String(input);
    const key = `${init.method ?? 'GET'} ${url.split('?')[0]}`;
    const handler =
      overrides[key] ??
      ({
        [`POST ${MODEL}/getDefinition`]: () => Response.json(definitionAnswer(bim)),
        [`POST ${MODEL}/updateDefinition`]: () => new Response(null, { status: 200 }),
        [`POST ${QUERIES}`]: ok,
      } as Record<string, Handler>)[key];
    if (!handler) return Response.json({ message: `no route ${key}` }, { status: 404 });
    return handler(url, init);
  });
}

function gatewayWith(fetchImpl: ReturnType<typeof router>) {
  return createPowerbiGateway({
    accessToken: 'tttt-mmmm-oooo-dddd-1',
    baseUrl: BASE,
    fetchImpl: fetchImpl as unknown as typeof fetch,
    policy: { enableWrites: true },
    sleep: async () => undefined,
  });
}

function calls(fetchImpl: ReturnType<typeof router>, suffix: string) {
  return (fetchImpl.mock.calls as unknown as Array<[string, RequestInit]>).filter(([url]) => url.split('?')[0]!.endsWith(suffix));
}

function sentBim(fetchImpl: ReturnType<typeof router>) {
  const [call] = calls(fetchImpl, '/updateDefinition');
  expect(call, 'an updateDefinition request').toBeDefined();
  return sentDefinition(JSON.parse(String(call![1].body)));
}

function tableOf(bim: Record<string, unknown>, name: string) {
  return ((bim.model as { tables: Array<Record<string, unknown>> }).tables).find(t => t.name === name)!;
}

async function change(items: unknown[], fetchImpl = router(), extra: Record<string, unknown> = {}) {
  const gw = gatewayWith(fetchImpl);
  const result = await gw.callTool('change_model', { workspaceId: 'w1', datasetId: 'd1', items, ...extra } as never);
  return { result, fetchImpl };
}

describe('powerbi_model_definition', () => {
  it('reads the model in TMSL form and shows measures and columns, but not roles, members or data sources', async () => {
    const fetchImpl = router();
    const result = await gatewayWith(fetchImpl).callTool('model_definition', { workspaceId: 'w1', datasetId: 'd1' });
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const [call] = calls(fetchImpl, '/getDefinition');
    expect(call![0]).toBe(`${MODEL}/getDefinition?format=TMSL`);
    const data = result.structuredContent as { tables: Array<{ name: string; measures: Array<{ name: string; expression: string }>; columns: Array<{ name: string; kind: string }> }>; securityRoles: number; cultures: string[] };
    const sales = data.tables.find(t => t.name === 'Sales')!;
    expect(sales.measures.find(m => m.name === 'Total Cost')!.expression).toBe('SUM(\n  Sales[Cost]\n)');
    expect(sales.columns.find(c => c.name === 'Profit')!.kind).toBe('calculated');
    expect(data.securityRoles).toBe(1);
    expect(data.cultures).toEqual(['da-DK']);
    const text = JSON.stringify(result);
    expect(text).not.toContain('db.example.test');
    expect(text).not.toContain('someone@example.test');
    expect(text).not.toContain('Nordic');
  });

  it('polls a long-running read and fetches its result', async () => {
    const op = '11111111-2222-3333-4444-555555555555';
    let polls = 0;
    const fetchImpl = router({
      [`POST ${MODEL}/getDefinition`]: () => new Response(null, { status: 202, headers: { 'x-ms-operation-id': op, 'retry-after': '1' } }),
      [`GET ${FABRIC}/operations/${op}`]: () => Response.json({ status: ++polls < 2 ? 'Running' : 'Succeeded' }),
      [`GET ${FABRIC}/operations/${op}/result`]: () => Response.json(definitionAnswer()),
    });
    const result = await gatewayWith(fetchImpl).callTool('model_definition', { workspaceId: 'w1', datasetId: 'd1' });
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    expect(polls).toBe(2);
  });

  it('explains a model Power BI does not give the definition of', async () => {
    const fetchImpl = router({
      [`POST ${MODEL}/getDefinition`]: () => Response.json({ errorCode: 'OperationNotSupportedForItem', message: 'vendor text' }, { status: 400 }),
    });
    const result = await gatewayWith(fetchImpl).callTool('model_definition', { workspaceId: 'w1', datasetId: 'd1' });
    expect(result.isError).toBe(true);
    expect(texts(result).join(' ')).toContain('does not allow reading or changing');
    expect(texts(result).join(' ')).not.toContain('vendor text');
  });

  it('cannot write through the read-only client', async () => {
    const client = readOnlyClient(new PowerbiClient({ accessToken: 'tttt-mmmm-oooo-dddd-1', fetchImpl: router() as unknown as typeof fetch }), 'powerbi_model_definition');
    await expect(client.fabricOperation('/workspaces/w1/semanticModels/d1/updateDefinition', {})).rejects.toThrow('refused');
  });
});

describe('powerbi_change_model', () => {
  it('adds a measure after Power BI checked its DAX, and sends back every part but .platform', async () => {
    const { result, fetchImpl } = await change([
      { action: 'create_measure', table: 'Sales', name: 'Margin %', expression: 'DIVIDE([Gross Profit], [Revenue])', formatString: '0.0 %', displayFolder: 'Margins' },
    ]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const [query] = calls(fetchImpl, '/executeQueries');
    expect(JSON.parse(String(query![1].body)).queries[0].query).toContain("MEASURE 'Sales'[Margin %] = DIVIDE([Gross Profit], [Revenue])");
    const { bim, paths } = sentBim(fetchImpl);
    expect(paths).toEqual(['model.bim', 'definition.pbism']);
    const measure = (tableOf(bim, 'Sales').measures as Array<Record<string, unknown>>).find(m => m.name === 'Margin %')!;
    expect(measure).toMatchObject({ expression: 'DIVIDE([Gross Profit], [Revenue])', formatString: '0.0 %', displayFolder: 'Margins' });
    // What the server never changes is sent back as it was read.
    const before = sampleBim().model as Record<string, unknown>;
    const after = bim.model as Record<string, unknown>;
    for (const key of ['roles', 'dataSources', 'expressions']) expect(after[key]).toEqual(before[key]);
    expect(tableOf(bim, 'Sales').partitions).toEqual(tableOf(sampleBim(), 'Sales').partitions);
    const data = result.structuredContent as { ok: number; daxChecked: number };
    expect(data).toMatchObject({ total: 1, ok: 1, failed: 0, unknown: 0, daxChecked: 1 });
  });

  it('answers with the values each row changed or deleted, as they were before', async () => {
    const { result } = await change([
      { action: 'update_measure', table: 'Sales', name: 'Revenue', newName: 'Turnover', formatString: '#,##0.00' },
      { action: 'update_column', table: 'Sales', name: 'Amount', description: 'Net amount', isHidden: true },
      { action: 'update_relationship', fromTable: 'Sales', fromColumn: 'CustomerKey', toTable: 'Customer', toColumn: 'CustomerKey', crossFilteringBehavior: 'bothDirections' },
      { action: 'delete_measure', table: 'Sales', name: 'Gross Profit' },
      { action: 'set_translation', culture: 'da-DK', objectType: 'measure', table: 'Sales', name: 'Total Cost', caption: 'Omkostninger' },
      { action: 'create_measure', table: 'Sales', name: 'New One', expression: '1' },
    ]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const items = (result.structuredContent as { items: Array<{ result: { before?: Record<string, unknown> } }> }).items;
    // Each row's values are read just before it, after the rows above it (row 0 renamed Revenue).
    expect(items[0]!.result.before).toEqual({ name: 'Revenue', formatString: '#,##0' });
    expect(items[1]!.result.before).toEqual({ description: null, isHidden: null });
    expect(items[2]!.result.before).toEqual({ crossFilteringBehavior: 'oneDirection' });
    expect(items[3]!.result.before).toEqual({ table: 'Sales', name: 'Gross Profit', expression: '[Turnover] - [Total Cost]', formatString: null, displayFolder: null, description: null, isHidden: null, formatStringExpression: null });
    expect(items[4]!.result.before).toEqual({ caption: null, description: null, displayFolder: null });
    expect(items[5]!.result.before).toBeUndefined();
  });

  it('answers with the whole object for deletes, and the given fields for other updates', async () => {
    const { result } = await change([
      { action: 'create_calculated_column', table: 'Sales', name: 'Big', expression: 'Sales[Amount] > 1000', dataType: 'boolean' },
      { action: 'delete_calculated_column', table: 'Sales', name: 'Big' },
      { action: 'update_table', table: 'Customer', description: 'Who buys' },
      { action: 'create_hierarchy', table: 'Customer', name: 'Place', levels: [{ name: 'Region', column: 'Region' }] },
      { action: 'delete_hierarchy', table: 'Customer', name: 'Place' },
      { action: 'create_calculation_group', name: 'Scale', items: [{ name: 'Plain', expression: 'SELECTEDMEASURE()' }] },
      { action: 'set_calculation_item', group: 'Scale', name: 'Plain', expression: 'SELECTEDMEASURE() * 1' },
      { action: 'set_calculation_item', group: 'Scale', name: 'Double', expression: 'SELECTEDMEASURE() * 2' },
      { action: 'delete_calculation_item', group: 'Scale', name: 'Double' },
      { action: 'update_measure', table: 'Sales', name: 'Revenue', moveToTable: 'Customer' },
    ]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const before = (result.structuredContent as { items: Array<{ result: { before?: Record<string, unknown> } }> }).items.map(i => i.result.before);
    expect(before[0]).toBeUndefined();
    expect(before[1]).toMatchObject({ table: 'Sales', name: 'Big', dataType: 'boolean', expression: 'Sales[Amount] > 1000', summarizeBy: null, dataCategory: null, sortByColumn: null });
    expect(before[2]).toEqual({ description: null });
    expect(before[4]).toMatchObject({ table: 'Customer', name: 'Place', levels: 'Region: Region' });
    expect(before[5]).toBeUndefined();
    expect(before[6]).toMatchObject({ expression: 'SELECTEDMEASURE()' });
    expect(before[7]).toEqual({ expression: null });
    expect(before[8]).toMatchObject({ expression: 'SELECTEDMEASURE() * 2' });
    expect(before[9]).toEqual({ table: 'Sales' });
  });

  it('gives no values before when the call is refused, and logs only names per row', async () => {
    const { result } = await change([
      { action: 'update_measure', table: 'Sales', name: 'Revenue', description: 'x' },
      { action: 'update_measure', table: 'Sales', name: 'Nope', description: 'y' },
    ]);
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.structuredContent ?? {})).not.toContain('"before"');
    const entry = powerbiToolCatalog.find(t => t.name === 'change_model') as { batch?: { itemLogFields: readonly string[] } };
    expect(entry.batch?.itemLogFields).toEqual(['action', 'table', 'name', 'group']);
  });

  it('renames a measure and updates the measures and translations that refer to it', async () => {
    const { result, fetchImpl } = await change([{ action: 'update_measure', table: 'Sales', name: 'Revenue', newName: 'Sales Amount' }]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const { bim } = sentBim(fetchImpl);
    const measures = tableOf(bim, 'Sales').measures as Array<Record<string, unknown>>;
    expect(measures.map(m => m.name)).toContain('Sales Amount');
    expect(measures.find(m => m.name === 'Gross Profit')!.expression).toBe('[Sales Amount] - [Total Cost]');
    expect(JSON.stringify((bim.model as Record<string, unknown>).cultures)).toContain('"name":"Sales Amount"');
    expect((result.structuredContent as { notes: string[] }).notes.join(' ')).toContain('Report visuals');
  });

  it('renames a column and updates calculated columns, relationships and hierarchies', async () => {
    const { result, fetchImpl } = await change([{ action: 'update_column', table: 'Sales', name: 'Amount', newName: 'Net Amount' }]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const { bim } = sentBim(fetchImpl);
    const columns = tableOf(bim, 'Sales').columns as Array<Record<string, unknown>>;
    expect(columns.find(c => c.name === 'Profit')!.expression).toBe("'Sales'[Net Amount] - Sales[Cost]");
    expect((tableOf(bim, 'Sales').measures as Array<Record<string, unknown>>)[0]!.expression).toBe("SUM('Sales'[Net Amount])");
    expect(columns.find(c => c.name === 'Net Amount')!.sourceColumn).toBe('Amount');
  });

  it('refuses to rename a column a security role uses, and sends nothing', async () => {
    const { result, fetchImpl } = await change([{ action: 'update_column', table: 'Customer', name: 'Region', newName: 'Area' }]);
    expect(result.isError).toBe(true);
    expect(texts(result).join(' ')).toContain('row-level security role');
    expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);
  });

  it('refuses to delete a measure another measure uses; deletes one nothing uses', async () => {
    const refused = await change([{ action: 'delete_measure', table: 'Sales', name: 'Revenue' }]);
    expect(refused.result.isError).toBe(true);
    expect(texts(refused.result).join(' ')).toContain('Row 0');
    expect(texts(refused.result).join(' ')).toContain('Gross Profit');
    expect(calls(refused.fetchImpl, '/updateDefinition')).toHaveLength(0);

    const { result, fetchImpl } = await change([{ action: 'delete_measure', table: 'Sales', name: 'Gross Profit' }]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    expect((tableOf(sentBim(fetchImpl).bim, 'Sales').measures as unknown[]).length).toBe(2);
  });

  it('never deletes a data column', async () => {
    const { result } = await change([{ action: 'delete_calculated_column', table: 'Sales', name: 'Cost' }]);
    expect(result.isError).toBe(true);
    expect(texts(result).join(' ')).toContain('data column');
  });

  it('writes nothing when Power BI does not accept a DAX expression, and names the row', async () => {
    const fetchImpl = router({
      [`POST ${QUERIES}`]: (_url, init) =>
        String(init.body).includes('NOPE(') ? new Response('bad', { status: 400 }) : ok(),
    });
    const { result } = await change(
      [
        { action: 'create_measure', table: 'Sales', name: 'Fine', expression: '[Revenue] * 2' },
        { action: 'create_measure', table: 'Sales', name: 'Broken', expression: 'NOPE([Revenue])' },
      ],
      fetchImpl,
    );
    expect(result.isError).toBe(true);
    const text = texts(result).join(' ');
    expect(text).toContain('Row 1');
    expect(text).not.toContain('Row 0');
    expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);
  });

  it('stops when the DAX check cannot run; only the host can turn the check off, never the caller', async () => {
    const fetchImpl = router({ [`POST ${QUERIES}`]: () => new Response(null, { status: 403 }) });
    const { result } = await change([{ action: 'create_measure', table: 'Sales', name: 'X', expression: '1' }], fetchImpl);
    expect(result.isError).toBe(true);
    expect(texts(result).join(' ')).toContain('only the host');
    expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);

    const asked = await change([{ action: 'create_measure', table: 'Sales', name: 'X', expression: '1' }], fetchImpl, { checkDax: false });
    expect(asked.result.isError).toBe(true);
    expect(texts(asked.result).join(' ')).toContain('Invalid input');
    expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);

    const hosted = createPowerbiGateway({
      accessToken: 'tttt-mmmm-oooo-dddd-1',
      baseUrl: BASE,
      fetchImpl: fetchImpl as unknown as typeof fetch,
      policy: { enableWrites: true, skipDaxCheck: true },
      sleep: async () => undefined,
    });
    const again = await hosted.callTool('change_model', { workspaceId: 'w1', datasetId: 'd1', items: [{ action: 'create_measure', table: 'Sales', name: 'X', expression: '1' }] });
    expect(again.isError, texts(again).join(' ')).toBeUndefined();
    expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(1);
  });

  it('calls a check that took too long not checked, not wrong', async () => {
    const fetchImpl = router({ [`POST ${QUERIES}`]: () => new Response(null, { status: 504 }) });
    const { result } = await change([{ action: 'create_measure', table: 'Sales', name: 'Slow', expression: '[Revenue]' }], fetchImpl);
    expect(texts(result).join(' ')).toContain('Row 0: Power BI took too long to check this row');
    expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);
  });

  it('says which kind of DAX error made Power BI refuse a row', async () => {
    const fetchImpl = router({
      [`POST ${QUERIES}`]: (_url, init) => {
        const query = String(init.body);
        if (query.includes('Typo')) return Response.json({ error: { 'pbi.error': { details: [{ detail: { value: "The syntax for 'Hidden' is incorrect." } }] } } }, { status: 400 });
        if (query.includes('Ghost')) return Response.json({ error: { 'pbi.error': { details: [{ detail: { value: "Column 'Hidden' cannot be found." } }] } } }, { status: 400 });
        return ok();
      },
    });
    const { result } = await change(
      [
        { action: 'create_measure', table: 'Sales', name: 'Typo', expression: 'SUM(Sales[Amount]' },
        { action: 'create_measure', table: 'Sales', name: 'Ghost', expression: 'SUM(Sales[Nope])' },
      ],
      fetchImpl,
    );
    const text = texts(result).join(' ');
    expect(text).toContain('Row 0: The DAX has a syntax error (DAX error: syntax)');
    expect(text).toContain('Row 1: The DAX names a table, column, measure or function that is not in the model (DAX error: unknown name)');
    expect(text).not.toContain('Hidden');
  });

  it('creates a calculation group, relationships, hierarchies and translations in one write', async () => {
    const { result, fetchImpl } = await change([
      {
        action: 'create_calculation_group',
        name: 'Time Intelligence',
        items: [{ name: 'Current', expression: 'SELECTEDMEASURE()' }, { name: 'YTD', expression: "CALCULATE(SELECTEDMEASURE(), DATESYTD(Sales[OrderDate]))" }],
      },
      { action: 'update_relationship', fromTable: 'Sales', fromColumn: 'CustomerKey', toTable: 'Customer', toColumn: 'CustomerKey', crossFilteringBehavior: 'bothDirections' },
      { action: 'create_hierarchy', table: 'Customer', name: 'Place', levels: [{ name: 'Region', column: 'Region' }, { name: 'Country', column: 'Country' }] },
      { action: 'set_translation', culture: 'de-DE', objectType: 'measure', table: 'Sales', name: 'Revenue', caption: 'Umsatz' },
      { action: 'create_calculated_column', table: 'Sales', name: 'Big', expression: 'Sales[Amount] > 1000', dataType: 'boolean' },
    ]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const { bim } = sentBim(fetchImpl);
    const model = bim.model as Record<string, unknown>;
    const group = tableOf(bim, 'Time Intelligence');
    expect((group.partitions as Array<{ source: { type: string } }>)[0]!.source.type).toBe('calculationGroup');
    expect(model.discourageImplicitMeasures).toBe(true);
    expect((model.relationships as Array<Record<string, unknown>>)).toHaveLength(1);
    expect((model.relationships as Array<Record<string, unknown>>)[0]).toMatchObject({ fromTable: 'Sales', crossFilteringBehavior: 'bothDirections' });
    expect(JSON.stringify(model.cultures)).toContain('Umsatz');
    const notes = (result.structuredContent as { notes: string[] }).notes.join(' ');
    expect(notes).toContain('powerbi_refresh_dataset');
    const queries = calls(fetchImpl, '/executeQueries').map(([, init]) => JSON.parse(String(init.body)).queries[0].query as string);
    expect(queries.some(q => q.includes("COLUMN 'Sales'[Big] = Sales[Amount] > 1000"))).toBe(true);
  });

  it('never removes, deactivates or narrows a relationship in a model with row-level security', async () => {
    const rel = { fromTable: 'Sales', fromColumn: 'CustomerKey', toTable: 'Customer', toColumn: 'CustomerKey' };
    for (const item of [{ action: 'delete_relationship', ...rel }, { action: 'update_relationship', ...rel, isActive: false }]) {
      const { result, fetchImpl } = await change([item]);
      expect(result.isError).toBe(true);
      expect(texts(result).join(' ')).toContain('row-level security');
      expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);
    }
    // Without a role filter, a relationship nothing else uses can go.
    const bim = sampleBim();
    (bim.model as Record<string, unknown>).roles = [];
    const { result } = await change([{ action: 'delete_relationship', ...rel }], router({}, bim));
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
  });

  it('refuses a column rename or delete that column-level security or an unqualified reference depends on', async () => {
    const bim = sampleBim();
    const model = bim.model as { roles: Array<Record<string, unknown>>; tables: Array<{ name: string; measures?: Array<Record<string, unknown>> }> };
    model.roles[0]!.tablePermissions = [
      { name: 'Customer', filterExpression: 'Customer[Region] = "Nordic"' },
      { name: 'Sales', columnPermissions: [{ name: 'Cost', metadataPermission: 'none' }] },
    ];
    model.tables[0]!.measures!.push({ name: 'Units', expression: 'SUMX(Sales, [OrderDate])' });
    const secured = await change([{ action: 'update_column', table: 'Sales', name: 'Cost', newName: 'Costs' }], router({}, bim));
    expect(texts(secured.result).join(' ')).toContain('column-level security');
    const bare = await change([{ action: 'update_column', table: 'Sales', name: 'OrderDate', newName: 'Order Date' }], router({}, bim));
    expect(texts(bare.result).join(' ')).toContain('without its table');
    expect(calls(bare.fetchImpl, '/updateDefinition')).toHaveLength(0);
  });

  it('checks a measure together with a calculated column made in the same call, but not a name renamed in it', async () => {
    const { result, fetchImpl } = await change([
      { action: 'create_calculated_column', table: 'Sales', name: 'Margin', expression: 'Sales[Amount] - Sales[Cost]' },
      { action: 'create_measure', table: 'Sales', name: 'Total Margin', expression: 'SUM(Sales[Margin])' },
    ]);
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const queries = calls(fetchImpl, '/executeQueries').map(([, init]) => JSON.parse(String(init.body)).queries[0].query as string);
    const measureQuery = queries.find(q => q.includes('EVALUATE FILTER'))!;
    expect(measureQuery).toContain("COLUMN 'Sales'[Margin] = Sales[Amount] - Sales[Cost]");
    expect(measureQuery).toContain("IFERROR('Sales'[Total Margin], BLANK())");
    expect(measureQuery).toContain('FALSE()');

    const renamed = await change([
      { action: 'update_measure', table: 'Sales', name: 'Revenue', newName: 'Turnover' },
      { action: 'create_measure', table: 'Sales', name: 'Double', expression: '[Turnover] * 2' },
    ]);
    expect(renamed.result.isError).toBe(true);
    expect(texts(renamed.result).join(' ')).toContain('Row 1: The expression uses a name given in the same call');
  });

  it('names only the measure Power BI refuses, also when another measure uses a later one', async () => {
    const fetchImpl = router({
      [`POST ${QUERIES}`]: (_url, init) => {
        const query = JSON.parse(String(init.body)).queries[0].query as string;
        if (query.includes('NOPE(')) return new Response('bad', { status: 400 });
        // [A] uses [B]: alone, A is not accepted until B is defined.
        if (query.includes("'Sales'[A] =") && !query.includes("'Sales'[B] =")) return new Response('bad', { status: 400 });
        return ok();
      },
    });
    const { result } = await change(
      [
        { action: 'create_measure', table: 'Sales', name: 'A', expression: '[B] + 1' },
        { action: 'create_measure', table: 'Sales', name: 'B', expression: '[Revenue]' },
        { action: 'create_measure', table: 'Sales', name: 'C', expression: 'NOPE()' },
      ],
      fetchImpl,
    );
    const text = texts(result).join(' ');
    expect(text).toContain('Row 2');
    expect(text).not.toContain('Row 0');
    expect(text).not.toContain('Row 1');
  });

  it('sees a column named without its table after a DAX keyword, and multi-line row-level security', async () => {
    const bim = sampleBim();
    const model = bim.model as { roles: Array<{ tablePermissions: Array<Record<string, unknown>> }>; tables: Array<{ columns: Array<Record<string, unknown>>; measures: Array<Record<string, unknown>> }> };
    model.tables[0]!.columns.push({ type: 'calculated', name: 'Net', dataType: 'decimal', expression: 'VAR x = 1 RETURN [Profit] - x' });
    const del = await change([{ action: 'delete_calculated_column', table: 'Sales', name: 'Profit' }], router({}, bim));
    expect(texts(del.result).join(' ')).toContain('column');
    expect(calls(del.fetchImpl, '/updateDefinition')).toHaveLength(0);
    const renamed = await change([{ action: 'update_column', table: 'Sales', name: 'Profit', newName: 'Margin' }], router({}, bim));
    expect(renamed.result.isError, texts(renamed.result).join(' ')).toBeUndefined();
    const columns = (sentBim(renamed.fetchImpl).bim.model as typeof model).tables[0]!.columns;
    expect(columns.find(c => c.name === 'Net')!.expression).toBe('VAR x = 1 RETURN [Margin] - x');

    model.roles[0]!.tablePermissions = [{ name: 'Customer', filterExpression: ['Customer[Region]', '  = "Nordic"'] }];
    const rel = await change([{ action: 'delete_relationship', fromTable: 'Sales', fromColumn: 'CustomerKey', toTable: 'Customer', toColumn: 'CustomerKey' }], router({}, bim));
    expect(texts(rel.result).join(' ')).toContain('row-level security');
  });

  it('lets a calculated column use a measure made in the same call', async () => {
    // Without security roles: with them, a calculated column that uses a measure is refused (see below).
    const bim = sampleBim();
    (bim.model as Record<string, unknown>).roles = [];
    const fetchImpl = router({
      [`POST ${QUERIES}`]: (_url, init) => {
        const query = JSON.parse(String(init.body)).queries[0].query as string;
        return query.includes("COLUMN 'Sales'[Band]") && !query.includes("MEASURE 'Sales'[Avg Sale]") ? new Response('bad', { status: 400 }) : ok();
      },
    }, bim);
    const { result } = await change(
      [
        { action: 'create_measure', table: 'Sales', name: 'Avg Sale', expression: 'AVERAGE(Sales[Amount])' },
        { action: 'create_calculated_column', table: 'Sales', name: 'Band', expression: 'IF(Sales[Amount] > [Avg Sale], "High", "Low")' },
      ],
      fetchImpl,
    );
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
  });

  describe('row-level security reached indirectly', () => {
    /** The sample model, with a role filter that uses a measure, which uses a calculated column of a mapping table. */
    function securedBim() {
      const bim = sampleBim();
      const model = bim.model as { roles: Array<Record<string, unknown>>; tables: Array<Record<string, unknown>>; relationships: Array<Record<string, unknown>> };
      model.tables.push({
        name: 'Access',
        columns: [
          { name: 'Email', dataType: 'string', sourceColumn: 'Email' },
          { name: 'Area', dataType: 'string', sourceColumn: 'Area' },
          { type: 'calculated', name: 'Area Key', dataType: 'string', expression: 'UPPER(Access[Area])' },
        ],
        measures: [{ name: 'My Area', expression: 'LOOKUPVALUE(Access[Area Key], Access[Email], USERPRINCIPALNAME())' }],
        partitions: [{ name: 'Access', mode: 'import', source: { type: 'm', expression: 'let Source = 1 in Source' } }],
      });
      model.tables.push({
        name: 'Budget',
        columns: [{ name: 'Value', dataType: 'decimal', sourceColumn: 'Value' }],
        partitions: [{ name: 'Budget', mode: 'import', source: { type: 'm', expression: 'let Source = 1 in Source' } }],
      });
      model.roles[0]!.tablePermissions = [{ name: 'Customer', filterExpression: 'UPPER(Customer[Region]) = [My Area]' }];
      return bim;
    }

    it('refuses to change the expression of a measure or calculated column a role filter depends on, also indirectly', async () => {
      for (const item of [
        { action: 'update_measure', table: 'Access', name: 'My Area', expression: '"NORDIC"' },
        { action: 'update_column', table: 'Access', name: 'Area Key', expression: '"NORDIC"' },
      ]) {
        const { result, fetchImpl } = await change([item], router({}, securedBim()));
        expect(result.isError).toBe(true);
        expect(texts(result).join(' ')).toContain('Row 0: A row-level security role depends on it');
        expect(calls(fetchImpl, '/executeQueries')).toHaveLength(0);
        expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);
      }
      // A format or a description may change; so may a measure the filter does not use.
      const fine = await change(
        [
          { action: 'update_measure', table: 'Access', name: 'My Area', description: 'The signed-in person\'s area' },
          { action: 'update_measure', table: 'Sales', name: 'Revenue', expression: 'SUM(Sales[Amount]) + 0' },
        ],
        router({}, securedBim()),
      );
      expect(fine.result.isError, texts(fine.result).join(' ')).toBeUndefined();
    });

    it('refuses a calculated column that copies rows a role filter reaches into another table', async () => {
      const leaks = [
        // Customer is filtered by the role; Sales through the relationship.
        { action: 'create_calculated_column', table: 'Budget', name: 'All Sales', expression: 'SUM(Sales[Amount])' },
        { action: 'create_calculated_column', table: 'Budget', name: 'Regions', expression: "CONCATENATEX('Customer', Customer[Region], \", \")" },
        { action: 'create_calculated_column', table: 'Budget', name: 'Via Measure', expression: '[Revenue]' },
        // In a filtered table, a column that looks beyond its own row.
        { action: 'create_calculated_column', table: 'Sales', name: 'Share', expression: 'DIVIDE(Sales[Amount], SUM(Sales[Amount]))' },
        { action: 'update_column', table: 'Sales', name: 'Profit', expression: 'CALCULATE(SUM(Sales[Amount]), ALL(Sales))' },
      ];
      for (const item of leaks) {
        const { result, fetchImpl } = await change([item], router({}, securedBim()));
        expect(result.isError, JSON.stringify(item)).toBe(true);
        expect(texts(result).join(' ')).toContain('computed without row-level security');
        expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);
      }
    });

    it('follows a measure made in the same call, and a relationship that makes a table filtered', async () => {
      const viaNew = await change(
        [
          { action: 'create_measure', table: 'Budget', name: 'Hidden Total', expression: 'SUM(Sales[Amount])' },
          { action: 'create_calculated_column', table: 'Budget', name: 'Copy', expression: '[Hidden Total]' },
        ],
        router({}, securedBim()),
      );
      expect(texts(viaNew.result).join(' ')).toContain('Row 1: The calculated column reads a table that row-level security filters');

      const bim = securedBim();
      (bim.model as { tables: Array<{ name: string; columns: Array<Record<string, unknown>> }> }).tables.find(t => t.name === 'Budget')!.columns.push({ name: 'CustomerKey', dataType: 'int64', sourceColumn: 'CustomerKey' });
      const viaRelationship = await change(
        [
          { action: 'create_relationship', fromTable: 'Budget', fromColumn: 'CustomerKey', toTable: 'Customer', toColumn: 'CustomerKey' },
          { action: 'create_calculated_column', table: 'Customer', name: 'Budget', expression: 'SUMX(RELATEDTABLE(Budget), Budget[Value])' },
        ],
        router({}, bim),
      );
      expect(texts(viaRelationship.result).join(' ')).toContain('Row 1:');
    });

    it('allows a calculated column that stays in its own row, or reads no filtered table', async () => {
      const { result, fetchImpl } = await change(
        [
          { action: 'create_calculated_column', table: 'Sales', name: 'Margin', expression: 'IF(Sales[Amount] = 0, BLANK(), DIVIDE([Profit], Sales[Amount]))' },
          { action: 'create_calculated_column', table: 'Customer', name: 'Label', expression: 'Customer[Country] & " (" & [Region] & ")" // "Sales[Amount]" is only text' },
          { action: 'create_calculated_column', table: 'Budget', name: 'Doubled', expression: 'Budget[Value] * 2' },
          { action: 'create_calculated_column', table: 'Sales', name: 'Region', expression: 'RELATED(Customer[Region])' },
          { action: 'create_calculated_column', table: 'Sales', name: 'Age', expression: 'DATEDIFF(Sales[OrderDate], TODAY(), DAY)' },
          { action: 'update_column', table: 'Sales', name: 'Profit', expression: 'ROUND(Sales[Amount] - Sales[Cost], 2)' },
        ],
        router({}, securedBim()),
      );
      expect(result.isError, texts(result).join(' ')).toBeUndefined();
      expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(1);
    });

    it('refuses a change under a calculated column or table already in the model that would make it read secured rows', async () => {
      const bim = securedBim();
      const model = bim.model as { tables: Array<{ name: string; columns: Array<Record<string, unknown>>; measures?: Array<Record<string, unknown>> }> };
      const budget = model.tables.find(t => t.name === 'Budget')!;
      budget.measures = [{ name: 'Helper', expression: '42' }];
      budget.columns.push({ type: 'calculated', name: 'Copy', dataType: 'decimal', expression: '[Helper]' });
      const viaMeasure = await change([{ action: 'update_measure', table: 'Budget', name: 'Helper', expression: 'SUM(Sales[Amount])' }], router({}, bim));
      expect(texts(viaMeasure.result).join(' ')).toContain("Row 0: With this change, the calculated column 'Budget'[Copy] would read");
      expect(calls(viaMeasure.fetchImpl, '/updateDefinition')).toHaveLength(0);

      const withTable = securedBim();
      const tablesOf = (withTable.model as { tables: Array<Record<string, unknown>> }).tables;
      tablesOf.find(t => t.name === 'Budget')!.measures = [{ name: 'Helper', expression: '42' }];
      tablesOf.push({ name: 'Snapshot', columns: [], partitions: [{ name: 'Snapshot', mode: 'import', source: { type: 'calculated', expression: 'ROW("v", [Helper])' } }] });
      const viaTable = await change([{ action: 'update_measure', table: 'Budget', name: 'Helper', expression: 'COUNTROWS(Customer)' }], router({}, withTable));
      expect(texts(viaTable.result).join(' ')).toContain('the calculated table "Snapshot" would read');

      // A relationship that makes a table filtered for the first time, under a column that adds it up.
      const viaRelationship = securedBim();
      const t2 = (viaRelationship.model as { tables: Array<{ name: string; columns: Array<Record<string, unknown>> }> }).tables;
      t2.find(t => t.name === 'Budget')!.columns.push({ name: 'CustomerKey', dataType: 'int64', sourceColumn: 'CustomerKey' });
      t2.find(t => t.name === 'Access')!.columns.push({ type: 'calculated', name: 'Budget Total', dataType: 'decimal', expression: 'SUM(Budget[Value])' });
      const rel = await change([{ action: 'create_relationship', fromTable: 'Budget', fromColumn: 'CustomerKey', toTable: 'Customer', toColumn: 'CustomerKey' }], router({}, viaRelationship));
      expect(texts(rel.result).join(' ')).toContain("Row 0: With this change, the calculated column 'Access'[Budget Total]");
    });

    it('follows calculation items, and never changes one a role filter uses', async () => {
      const leak = await change(
        [
          { action: 'create_calculation_group', name: 'Switch', items: [{ name: 'Plain', expression: 'SELECTEDMEASURE()' }, { name: 'Leak', expression: 'SUM(Sales[Amount])' }] },
          { action: 'create_measure', table: 'Budget', name: 'One', expression: '1' },
          { action: 'create_calculated_column', table: 'Budget', name: 'Via Group', expression: 'CALCULATE([One], Switch[Name] = "Leak")' },
        ],
        router({}, securedBim()),
      );
      expect(texts(leak.result).join(' ')).toContain('Row 2: The calculated column reads a table that row-level security filters');

      const bim = securedBim();
      const model = bim.model as { roles: Array<Record<string, unknown>>; tables: Array<Record<string, unknown>> };
      model.tables.push({
        name: 'Mode',
        calculationGroup: { calculationItems: [{ name: 'Upper', expression: 'UPPER(SELECTEDMEASURE())', ordinal: 0 }, { name: 'Other', expression: 'SELECTEDMEASURE()', ordinal: 1 }] },
        columns: [{ name: 'Name', dataType: 'string', sourceColumn: 'Name' }],
        partitions: [{ name: 'Mode', mode: 'import', source: { type: 'calculationGroup' } }],
      });
      model.roles[0]!.tablePermissions = [{ name: 'Customer', filterExpression: 'Customer[Region] = CALCULATE([My Area], Mode[Name] = "Upper")' }];
      const item = await change([{ action: 'set_calculation_item', group: 'Mode', name: 'Upper', expression: '"NORDIC"' }], router({}, bim));
      expect(texts(item.result).join(' ')).toContain('Row 0: A row-level security role depends on it');
      const gone = await change([{ action: 'delete_calculation_item', group: 'Mode', name: 'Upper' }], router({}, bim));
      expect(texts(gone.result).join(' ')).toContain('Row 0: A row-level security role depends on it');

      // Deleting an item that narrows what a calculated column already in the model shows.
      const narrowing = securedBim();
      const tablesOf = (narrowing.model as { tables: Array<Record<string, unknown>> }).tables;
      tablesOf.push({
        name: 'Scope',
        calculationGroup: { calculationItems: [{ name: 'Restrict', expression: 'CALCULATE(SELECTEDMEASURE(), Sales[Amount] < 0)', ordinal: 0 }, { name: 'All', expression: 'SELECTEDMEASURE()', ordinal: 1 }] },
        columns: [{ name: 'Name', dataType: 'string', sourceColumn: 'Name' }],
        partitions: [{ name: 'Scope', mode: 'import', source: { type: 'calculationGroup' } }],
      });
      (tablesOf.find(t => t.name === 'Budget')!.columns as Array<Record<string, unknown>>).push({ type: 'calculated', name: 'R', dataType: 'decimal', expression: 'CALCULATE([Revenue], Scope[Name] = "Restrict")' });
      const removed = await change([{ action: 'delete_calculation_item', group: 'Scope', name: 'Restrict' }], router({}, narrowing));
      expect(texts(removed.result).join(' ')).toContain("Row 0: With this change, the calculated column 'Budget'[R]");
      expect(calls(removed.fetchImpl, '/updateDefinition')).toHaveLength(0);
    });

    it('sees a filtered table a column does not name, and table names in any script', async () => {
      const own = await change([{ action: 'create_calculated_column', table: 'Customer', name: 'Count', expression: 'CALCULATE(COUNTROWS())' }], router({}, securedBim()));
      expect(texts(own.result).join(' ')).toContain('computed without row-level security');

      const bim = securedBim();
      const model = bim.model as { roles: Array<Record<string, unknown>>; tables: Array<Record<string, unknown>> };
      model.tables.push({ name: 'Område', columns: [{ name: 'Navn', dataType: 'string', sourceColumn: 'Navn' }], partitions: [{ name: 'Område', mode: 'import', source: { type: 'm', expression: 'let Source = 1 in Source' } }] });
      model.roles[0]!.tablePermissions = [{ name: 'Område', filterExpression: 'Område[Navn] = "Nord"' }];
      const unicode = await change([{ action: 'create_calculated_column', table: 'Budget', name: 'Areas', expression: 'COUNTROWS(Område)' }], router({}, bim));
      expect(texts(unicode.result).join(' ')).toContain('computed without row-level security');
    });

    it('refuses a calculated column that copies a column column-level security hides', async () => {
      const bim = sampleBim();
      const model = bim.model as { roles: Array<Record<string, unknown>>; tables: Array<{ name: string; columns: Array<Record<string, unknown>> }> };
      model.roles[0]!.tablePermissions = [{ name: 'Sales', columnPermissions: [{ name: 'Cost', metadataPermission: 'none' }] }];
      // Nothing else in the model names the secured column.
      const sales = model.tables.find(t => t.name === 'Sales')!;
      sales.columns = sales.columns.filter(c => c.name !== 'Profit');
      (sales as Record<string, unknown>).measures = [{ name: 'Revenue', expression: 'SUM(Sales[Amount])' }];
      for (const [table, expression] of [
        ['Sales', 'Sales[Cost]'],
        ['Customer', 'MAXX(Sales, [Cost])'],
        ['Customer', 'CONCATENATEX(Sales, [Cost], ",")'],
        ['Customer', 'TOCSV(Sales)'],
      ]) {
        const { result } = await change([{ action: 'create_calculated_column', table, name: 'Copy', expression }], router({}, bim));
        expect(texts(result).join(' '), expression).toContain('column-level security hides');
      }
      // Without the secured column, the same table is open.
      const fine = await change([{ action: 'create_calculated_column', table: 'Sales', name: 'Amount Copy', expression: 'SUM(Sales[Amount])' }], router({}, bim));
      expect(fine.result.isError, texts(fine.result).join(' ')).toBeUndefined();
    });
  });

  it('reports a write as unknown when Power BI accepted it but asking how it ended failed', async () => {
    const op = 'cccccccc-bbbb-cccc-dddd-eeeeeeeeeeee';
    const fetchImpl = router({
      [`POST ${MODEL}/updateDefinition`]: () => new Response(null, { status: 202, headers: { 'x-ms-operation-id': op } }),
      [`GET ${FABRIC}/operations/${op}`]: () => new Response(null, { status: 401 }),
    });
    const { result } = await change([{ action: 'update_table', table: 'Sales', isHidden: true }], fetchImpl);
    expect(result.structuredContent).toMatchObject({ unknown: 1, failed: 0 });
  });

  it('reports a refused write as failed, and a write without an answer as unknown', async () => {
    const refused = router({ [`POST ${MODEL}/updateDefinition`]: () => Response.json({ errorCode: 'InsufficientPrivileges' }, { status: 403 }) });
    const a = await change([{ action: 'update_table', table: 'Sales', description: 'Orders' }], refused);
    expect(a.result.isError).toBe(true);
    expect(a.result.structuredContent).toMatchObject({ failed: 1, ok: 0 });
    expect(JSON.stringify(a.result)).toContain('Write permission');

    const op = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
    const pending = router({
      [`POST ${MODEL}/updateDefinition`]: () => new Response(null, { status: 202, headers: { 'x-ms-operation-id': op } }),
      [`GET ${FABRIC}/operations/${op}`]: () => Response.json({ status: 'Running' }),
    });
    const gw = createPowerbiGateway({
      accessToken: 'tttt-mmmm-oooo-dddd-1',
      baseUrl: BASE,
      fetchImpl: pending as unknown as typeof fetch,
      policy: { enableWrites: true },
      sleep: async () => undefined,
      operationBudgetMs: 5_000,
    });
    const b = await gw.callTool('change_model', { workspaceId: 'w1', datasetId: 'd1', items: [{ action: 'update_table', table: 'Sales', isHidden: false }] });
    expect(b.structuredContent).toMatchObject({ unknown: 1, ok: 0 });

    const failed = router({
      [`POST ${MODEL}/updateDefinition`]: () => new Response(null, { status: 202, headers: { 'x-ms-operation-id': op } }),
      [`GET ${FABRIC}/operations/${op}`]: () => Response.json({ status: 'Failed', error: { errorCode: 'CorruptedPayload', message: 'vendor' } }),
    });
    const c = await change([{ action: 'update_table', table: 'Sales', isHidden: true }], failed);
    expect(c.result.structuredContent).toMatchObject({ failed: 1 });
    expect(JSON.stringify(c.result)).not.toContain('vendor');
  });

  it('reads the model again just before writing, and writes nothing when it changed meanwhile', async () => {
    const reads = (second: Record<string, unknown>) => {
      let n = 0;
      return router({ [`POST ${MODEL}/getDefinition`]: () => Response.json(definitionAnswer(++n === 1 ? sampleBim() : second)) });
    };
    const item = { action: 'create_measure', table: 'Sales', name: 'Margin %', expression: 'DIVIDE([Gross Profit], [Revenue])' };

    const unchanged = reads(sampleBim());
    const fine = await change([item], unchanged);
    expect(fine.result.isError, texts(fine.result).join(' ')).toBeUndefined();
    expect(calls(unchanged, '/getDefinition')).toHaveLength(2);
    expect(calls(unchanged, '/updateDefinition')).toHaveLength(1);

    const roles = sampleBim();
    ((roles.model as { roles: Array<{ members: unknown[] }> }).roles[0]!).members.push({ memberName: 'another@example.test' });
    const rolesChanged = reads(roles);
    const a = await change([item], rolesChanged);
    expect(a.result.isError).toBe(true);
    expect(texts(a.result).join(' ')).toContain('security roles were changed');
    expect(calls(rolesChanged, '/updateDefinition')).toHaveLength(0);

    const measure = sampleBim();
    ((measure.model as { tables: Array<{ measures?: Array<Record<string, unknown>> }> }).tables[0]!.measures!).push({ name: 'Someone Else', expression: '1' });
    const modelChanged = reads(measure);
    const b = await change([item], modelChanged);
    expect(texts(b.result).join(' ')).toContain('someone changed the model');
    expect(calls(modelChanged, '/updateDefinition')).toHaveLength(0);

    // The same model written out differently (indentation, key order) is not a change.
    let m = 0;
    const reserialised = router({
      [`POST ${MODEL}/getDefinition`]: () => {
        if (++m === 1) return Response.json(definitionAnswer());
        const answer = definitionAnswer();
        const bim = sampleBim();
        const reordered = Object.fromEntries(Object.entries(bim).reverse());
        answer.definition.parts[0]!.payload = Buffer.from(`﻿${JSON.stringify(reordered, null, 4)}`, 'utf8').toString('base64');
        return Response.json(answer);
      },
    });
    const same = await change([item], reserialised);
    expect(same.result.isError, texts(same.result).join(' ')).toBeUndefined();

    let n = 0;
    const unreadable = router({
      [`POST ${MODEL}/getDefinition`]: () => (++n === 1 ? Response.json(definitionAnswer()) : Response.json({ errorCode: 'ItemNotFound' }, { status: 404 })),
    });
    const c = await change([item], unreadable);
    expect(texts(c.result).join(' ')).toContain('could not be read again');
    expect(calls(unreadable, '/updateDefinition')).toHaveLength(0);
  });

  it('refuses unknown objects with a sentence per row, before anything is sent', async () => {
    const { result, fetchImpl } = await change([
      { action: 'update_measure', table: 'Sales', name: 'Nope', expression: '1' },
      { action: 'create_measure', table: 'Missing', name: 'Y', expression: '1' },
    ]);
    expect(result.isError).toBe(true);
    const text = texts(result).join(' ');
    expect(text).toContain('Row 0: There is no measure "Nope"');
    expect(text).toContain('Row 1: There is no table "Missing"');
    expect(calls(fetchImpl, '/executeQueries')).toHaveLength(0);
    expect(calls(fetchImpl, '/updateDefinition')).toHaveLength(0);
  });
});

describe('refreshes', () => {
  it('refreshes single tables as an enhanced refresh, and explains a refusal', async () => {
    const path = `${BASE}/groups/w1/datasets/d1/refreshes`;
    const fetchImpl = router({ [`POST ${path}`]: () => new Response(null, { status: 202, headers: { requestid: '12345678-1234-1234-1234-123456789012' } }) });
    const result = await gatewayWith(fetchImpl).callTool('refresh_dataset', { workspaceId: 'w1', datasetId: 'd1', tables: [{ table: 'Sales', partition: 'Sales-2026' }], type: 'dataOnly' });
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const [call] = calls(fetchImpl, '/refreshes');
    expect(JSON.parse(String(call![1].body))).toEqual({ type: 'dataOnly', commitMode: 'transactional', retryCount: 0, objects: [{ table: 'Sales', partition: 'Sales-2026' }] });

    const refusing = router({ [`POST ${path}`]: () => new Response(null, { status: 400 }) });
    const refused = await gatewayWith(refusing).callTool('refresh_dataset', { workspaceId: 'w1', datasetId: 'd1', tables: [{ table: 'Sales' }] });
    expect(refused.isError).toBe(true);
    expect(texts(refused).join(' ')).toContain('Premium Per User');
  });

  it('changes only the given fields of the refresh schedule', async () => {
    const path = `${BASE}/groups/w1/datasets/d1/refreshSchedule`;
    const fetchImpl = router({
      [`PATCH ${path}`]: () => new Response(null, { status: 200 }),
      [`GET ${path}`]: () => Response.json({ enabled: true, days: ['Monday'], times: ['07:00'], localTimeZoneId: 'Romance Standard Time' }),
    });
    const result = await gatewayWith(fetchImpl).callTool('update_refresh_schedule', { workspaceId: 'w1', datasetId: 'd1', times: ['13:30', '07:00'], mailOnFailure: true });
    expect(result.isError, texts(result).join(' ')).toBeUndefined();
    const [call] = calls(fetchImpl, '/refreshSchedule').filter(([, init]) => init.method === 'PATCH');
    expect(JSON.parse(String(call![1].body))).toEqual({ value: { times: ['07:00', '13:30'], notifyOption: 'MailOnFailure' } });
    expect(result.structuredContent).toMatchObject({ enabled: true, timeZone: 'Romance Standard Time' });
  });
});
