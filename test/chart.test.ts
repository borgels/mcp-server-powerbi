// Chart-ready data (powerbi_chart_data): the DAX built from names, the shape of the answer, geography, time series
// with empty periods, hierarchies, top N with the rest, comparisons and the checks on the input.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { comparisonRange, hierarchyDax, MAX_PERIODS, otherDax, periodsOf, seriesDax } from '../src/powerbi/chart.js';
import { countryOf, geoKindOf } from '../src/powerbi/geo.js';
import { createPowerbiGateway, type GatewayJsonObject } from '../src/gateway.js';
import { findTool, mcpToolResult } from '../src/tools/powerbi.js';
import { BASE } from './helpers.js';

const originalEnv = { ...process.env };

beforeEach(() => {
  for (const name of Object.keys(process.env)) {
    if (name.startsWith('POWERBI_')) delete process.env[name];
  }
});

afterEach(() => {
  process.env = { ...originalEnv };
});

const D = '66666666-7777-4888-9999-000000000000';
const rows = (list: Array<Record<string, unknown>>) => ({ results: [{ tables: [{ rows: list }] }] });

/** A gateway whose Execute Queries answers by the first rule whose test matches the DAX. */
function gatewayAnswering(rules: Array<[(dax: string) => boolean, Array<Record<string, unknown>>]>) {
  const queries: string[] = [];
  const fetchImpl = vi.fn(async (input: string | URL | Request, init?: RequestInit) => {
    const url = String(input).split('?')[0] ?? '';
    if (init?.method !== 'POST' || url !== `${BASE}/datasets/${D}/executeQueries`) {
      return new Response('{}', { status: 404, headers: { 'content-type': 'application/json' } });
    }
    const dax = (JSON.parse(String(init.body)) as { queries: Array<{ query: string }> }).queries[0]?.query ?? '';
    queries.push(dax);
    const rule = rules.find(([test]) => test(dax));
    return new Response(JSON.stringify(rows(rule ? rule[1] : [])), { status: 200, headers: { 'content-type': 'application/json' } });
  });
  const gw = createPowerbiGateway({ accessToken: 'tttt-cccc-hhhh-aaaa-1', baseUrl: BASE, fetchImpl: fetchImpl as unknown as typeof fetch });
  return { gw, queries };
}

type Answer = { fields: Array<Record<string, unknown>>; rows: unknown[][]; [key: string]: unknown };

async function chart(gw: ReturnType<typeof createPowerbiGateway>, input: GatewayJsonObject): Promise<Answer> {
  const result = await gw.callTool('chart_data', { datasetId: D, ...input });
  expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
  // The answer fits the declared form, so the MCP server returns it as structuredContent too.
  const tool = findTool('powerbi_chart_data')!;
  expect(mcpToolResult(tool, result.structuredContent).structuredContent).toBeDefined();
  return result.structuredContent as unknown as Answer;
}

const names = (answer: Answer) => answer.fields.map(field => field.name);

describe('geography', () => {
  it('knows countries by code and by name in several languages, and guesses nothing', () => {
    expect(countryOf('DK')).toEqual({ alpha2: 'DK', alpha3: 'DNK' });
    expect(countryOf('deu')).toEqual({ alpha2: 'DE', alpha3: 'DEU' });
    expect(countryOf('Tyskland')?.alpha3).toBe('DEU');
    expect(countryOf('Dänemark')?.alpha3).toBe('DNK');
    expect(countryOf('Sverige')?.alpha3).toBe('SWE');
    expect(countryOf('United Kingdom')?.alpha3).toBe('GBR');
    expect(countryOf('USA')?.alpha3).toBe('USA');
    expect(countryOf('Côte d’Ivoire')?.alpha3).toBe('CIV');
    expect(countryOf('Jutland')).toBeUndefined();
    expect(countryOf('Nordics')).toBeUndefined();
    expect(countryOf(42)).toBeUndefined();
  });

  it('marks a column by its name and its values', () => {
    expect(geoKindOf('Country', ['Denmark', 'Sweden', 'Atlantis'])).toBe('country');
    expect(geoKindOf('Market', ['Denmark', 'Sweden', 'Norway'])).toBe('country');
    expect(geoKindOf('Market', ['Denmark', 'Online'])).toBeUndefined();
    expect(geoKindOf('Land', ['Bayern', 'Hessen'])).toBeUndefined();
    expect(geoKindOf('Postnummer', ['8000', '2100'])).toBe('postal_code');
    expect(geoKindOf('Kommune', ['Aarhus'])).toBe('municipality');
    expect(geoKindOf('Region', ['Midtjylland'])).toBe('region');
    expect(geoKindOf('City', ['Aarhus'])).toBe('city');
    expect(geoKindOf('Latitude', [56.15, 55.68])).toBe('latitude');
    expect(geoKindOf('Longitude', [10.2, 512])).toBeUndefined();
  });
});

describe('periods', () => {
  it('cuts a range into periods, weeks from Monday, with partial first and last periods', () => {
    const months = periodsOf('2026-01-15', '2026-03-10', 'month').map(p => [p.label, p.start, p.end].map(d => d.toISOString().slice(0, 10)));
    expect(months).toEqual([
      ['2026-01-01', '2026-01-15', '2026-02-01'],
      ['2026-02-01', '2026-02-01', '2026-03-01'],
      ['2026-03-01', '2026-03-01', '2026-03-11'],
    ]);
    // 2026-12-02 is a Wednesday.
    expect(periodsOf('2026-12-02', '2026-12-14', 'week').map(p => p.label.toISOString().slice(0, 10))).toEqual([
      '2026-11-30',
      '2026-12-07',
      '2026-12-14',
    ]);
    expect(periodsOf('2026-02-10', '2027-01-01', 'quarter')).toHaveLength(5);
    expect(() => periodsOf('2020-01-01', '2026-12-31', 'day')).toThrow(String(MAX_PERIODS));
  });

  it('finds the comparison range', () => {
    expect(comparisonRange('2026-01-01', '2026-06-30', 'previous_year', 'month')).toMatchObject({ from: '2025-01-01', to: '2025-06-30' });
    // The previous period ends on the last day of its month or quarter.
    expect(comparisonRange('2026-01-01', '2026-06-30', 'previous_period', 'month')).toMatchObject({ from: '2025-07-01', to: '2025-12-31' });
    expect(comparisonRange('2026-04-01', '2026-04-30', 'previous_period', 'month')).toMatchObject({ from: '2026-03-01', to: '2026-03-31' });
    expect(comparisonRange('2026-04-01', '2026-06-30', 'previous_period', 'quarter')).toMatchObject({ from: '2026-01-01', to: '2026-03-31' });
    expect(comparisonRange('2026-03-01', '2026-03-31', 'previous_period', 'month')).toMatchObject({ from: '2026-02-01', to: '2026-02-28' });
    expect(comparisonRange('2026-03-01', '2026-03-10', 'previous_period')).toMatchObject({ from: '2026-02-19', to: '2026-02-28' });
    expect(comparisonRange('2028-02-29', '2028-03-31', 'previous_year')).toMatchObject({ from: '2027-02-28', to: '2027-03-31' });
    expect(comparisonRange('2028-01-01', '2028-02-28', 'previous_year', 'month')).toMatchObject({ from: '2027-01-01', to: '2027-02-28' });
    expect(comparisonRange('2027-02-01', '2027-02-28', 'previous_year', 'month')).toMatchObject({ from: '2026-02-01', to: '2026-02-28' });
  });
});

describe('DAX built from names', () => {
  const base = { datasetId: D, measures: ["Sales ]Amount"] };

  it('builds a time series over every period, the measure computed per period by Power BI', () => {
    const input = {
      ...base,
      groupBy: [{ table: "Geo 'EU'", column: 'Country' }],
      filters: [{ column: { table: 'Product', column: 'Line' }, values: ['Jam'] }],
      time: { column: { table: 'Date', column: 'Date' }, from: '2026-01-15', to: '2026-02-28', grain: 'month' as const },
    };
    expect(seriesDax(input, periodsOf('2026-01-15', '2026-02-28', 'month'), { from: '2026-01-15', to: '2026-02-28' })).toBe(
      [
        'EVALUATE',
        'VAR __periods = UNION(ROW("__start", DATE(2026, 1, 15), "__end", DATE(2026, 2, 1)), ROW("__start", DATE(2026, 2, 1), "__end", DATE(2026, 3, 1)))',
        "VAR __groups = SUMMARIZECOLUMNS('Geo ''EU'''[Country], TREATAS({\"Jam\"}, 'Product'[Line]), " +
          "FILTER(ALL('Date'[Date]), 'Date'[Date] >= DATE(2026, 1, 15) && 'Date'[Date] < DATE(2026, 3, 1)), \"__a1\", [Sales ]]Amount])",
        'RETURN FILTER(ADDCOLUMNS(CROSSJOIN(__periods, __groups), "__v1", VAR __s = [__start] VAR __e = [__end] RETURN ' +
          "CALCULATE([Sales ]]Amount], KEEPFILTERS(TREATAS({\"Jam\"}, 'Product'[Line])), " +
          "FILTER(ALL('Date'[Date]), 'Date'[Date] >= __s && 'Date'[Date] < __e))), NOT ISBLANK([__v1]))",
      ].join('\n'),
    );
  });

  it('builds subtotals with ROLLUPADDISSUBTOTAL and the rest after a top N with KEEPFILTERS', () => {
    const groups = [{ table: 'Geo', column: 'Country' }, { table: 'Geo', column: 'City' }];
    expect(hierarchyDax({ ...base, groupBy: groups, hierarchy: true }, undefined)).toBe(
      "EVALUATE\nSUMMARIZECOLUMNS(ROLLUPADDISSUBTOTAL('Geo'[Country], \"__s1\", 'Geo'[City], \"__s2\"), \"__v1\", [Sales ]]Amount])",
    );
    expect(otherDax({ ...base, groupBy: [groups[0]!], topN: 2 }, undefined, ['Denmark', 'Say "hi"', null])).toBe(
      "EVALUATE\nROW(\"__v1\", CALCULATE([Sales ]]Amount], KEEPFILTERS(FILTER(ALL('Geo'[Country]), " +
        "NOT ('Geo'[Country] IN {\"Denmark\", \"Say \"\"hi\"\"\"}) && NOT ISBLANK('Geo'[Country])))))",
    );
  });
});

describe('powerbi_chart_data', () => {
  it('returns a time series per country with every period, empty ones as null, and ISO codes for a map', async () => {
    const { gw, queries } = gatewayAnswering([
      [
        () => true,
        [
          { '[__start]': '2026-01-01T00:00:00', '[__end]': '2026-02-01T00:00:00', 'Geo[Country]': 'Denmark', '[__a1]': 1, '[__v1]': 10 },
          { '[__start]': '2026-03-01T00:00:00', '[__end]': '2026-04-01T00:00:00', 'Geo[Country]': 'Denmark', '[__a1]': 1, '[__v1]': 30 },
          { '[__start]': '2026-02-01T00:00:00', '[__end]': '2026-03-01T00:00:00', 'Geo[Country]': 'Tyskland', '[__a1]': 1, '[__v1]': 70 },
        ],
      ],
    ]);
    const answer = await chart(gw, {
      measures: ['Sales'],
      groupBy: [{ table: 'Geo', column: 'Country' }],
      time: { column: { table: 'Date', column: 'Date' }, from: '2026-01-01', to: '2026-03-31', grain: 'month' },
      units: { Sales: 'EUR' },
    });
    expect(queries).toHaveLength(1);
    expect(names(answer)).toEqual(['Period', 'Country', 'Country ISO2', 'Country ISO3', 'Sales']);
    expect(answer.fields.map(field => [field.role, field.dataType, field.geo, field.unit])).toEqual([
      ['time', 'date', null, null],
      ['dimension', 'string', 'country', null],
      ['geo_code', 'string', 'iso_alpha2', null],
      ['geo_code', 'string', 'iso_alpha3', null],
      ['measure', 'number', null, 'EUR'],
    ]);
    // Germany first: the larger total.
    expect(answer.rows).toEqual([
      ['2026-01-01', 'Tyskland', 'DE', 'DEU', null],
      ['2026-01-01', 'Denmark', 'DK', 'DNK', 10],
      ['2026-02-01', 'Tyskland', 'DE', 'DEU', 70],
      ['2026-02-01', 'Denmark', 'DK', 'DNK', null],
      ['2026-03-01', 'Tyskland', 'DE', 'DEU', null],
      ['2026-03-01', 'Denmark', 'DK', 'DNK', 30],
    ]);
    expect(answer.time).toMatchObject({ field: 'Period', grain: 'month', periods: 3, partialFirst: false, partialLast: false });
    expect((answer.suggestedViews as string[]).join(' ')).toMatch(/line chart.*choropleth/);
  });

  it('returns the top N, the rest as "Other" and the same members a year earlier with the change', async () => {
    const { gw, queries } = gatewayAnswering([
      [dax => dax.startsWith('EVALUATE\nROW') && dax.includes('>= DATE(2026, 1, 1)'), [{ '[__v1]': 5 }]],
      [dax => dax.startsWith('EVALUATE\nROW'), [{ '[__v1]': 4 }]],
      [dax => dax.includes('>= DATE(2026, 1, 1)'), [{ 'Product[Name]': 'Jam', '[__v1]': 30 }, { 'Product[Name]': 'Tea', '[__v1]': 20 }]],
      [dax => dax.includes('>= DATE(2025, 1, 1)'), [{ 'Product[Name]': 'Jam', '[__v1]': 20 }]],
    ]);
    const answer = await chart(gw, {
      measures: ['Sales'],
      groupBy: [{ table: 'Product', column: 'Name' }],
      time: { column: { table: 'Date', column: 'Date' }, from: '2026-01-01', to: '2026-12-31' },
      topN: 2,
      compare: 'previous_year',
    });
    expect(queries).toHaveLength(4);
    // The comparison run reads only this year's top members, and its rest leaves the same members out.
    expect(queries[2]).toContain('TREATAS({"Jam", "Tea"}, \'Product\'[Name])');
    expect(queries[2]).not.toContain('TOPN');
    expect(queries[3]).toContain('NOT (\'Product\'[Name] IN {"Jam", "Tea"})');
    expect(names(answer)).toEqual(['Name', 'Sales', 'Sales (previous year)', 'Sales change', 'Sales change ratio']);
    expect(answer.rows).toEqual([
      ['Jam', 30, 20, 10, 0.5],
      ['Tea', 20, null, null, null],
      ['Other', 5, 4, 1, 0.25],
    ]);
    expect(answer.topN).toEqual({ n: 2, otherRow: true });
    expect(answer.compare).toEqual({ kind: 'previous_year', from: '2025-01-01', to: '2025-12-31', complete: true });
  });

  it('returns a hierarchy with a level per row and one measure against another', async () => {
    const { gw } = gatewayAnswering([
      [
        () => true,
        [
          { 'Geo[Country]': null, 'Geo[City]': null, '[__s1]': true, '[__s2]': true, '[__v1]': 100, '[__v2]': 80 },
          { 'Geo[Country]': 'Denmark', 'Geo[City]': null, '[__s1]': false, '[__s2]': true, '[__v1]': 100, '[__v2]': 80 },
          { 'Geo[Country]': 'Denmark', 'Geo[City]': 'Aarhus', '[__s1]': false, '[__s2]': false, '[__v1]': 100, '[__v2]': 0 },
        ],
      ],
    ]);
    const answer = await chart(gw, {
      measures: ['Sales', 'Budget'],
      groupBy: [{ table: 'Geo', column: 'Country' }, { table: 'Geo', column: 'City' }],
      hierarchy: true,
      versus: 'Budget',
    });
    expect(names(answer)).toEqual(['Country', 'Country ISO2', 'Country ISO3', 'City', 'Level', 'Sales', 'Budget', 'Sales vs Budget', 'Sales vs Budget ratio']);
    expect(answer.rows).toEqual([
      [null, null, null, null, 0, 100, 80, 20, 0.25],
      ['Denmark', 'DK', 'DNK', null, 1, 100, 80, 20, 0.25],
      ['Denmark', 'DK', 'DNK', 'Aarhus', 2, 100, 0, 100, null],
    ]);
    expect(answer.hierarchy).toEqual(['Country', 'City']);
    expect(answer.fields.find(field => field.name === 'City')?.geo).toBe('city');
  });

  it('refuses inputs it cannot answer correctly, before anything is sent', async () => {
    const { gw, queries } = gatewayAnswering([]);
    const time = { column: { table: 'Date', column: 'Date' }, from: '2026-01-01', to: '2026-12-31' };
    const bad: GatewayJsonObject[] = [
      { measures: ['Sales'], compare: 'previous_year' },
      { measures: ['Sales'], versus: 'Budget' },
      { measures: ['Sales'], versus: 'Sales' },
      { measures: ['Sales'], topN: 3, groupBy: [{ table: 'A', column: 'B' }, { table: 'A', column: 'C' }] },
      { measures: ['Sales'], hierarchy: true },
      { measures: ['Sales'], groupBy: [{ table: 'Date', column: 'Date' }], time: { ...time, grain: 'month' } },
      { measures: ['Sales'], time: { ...time, from: '2027-01-01' } },
      { measures: ['Sales'], time: { ...time, from: '2020-01-01', grain: 'day' } },
      { measures: ['Sales'], units: { Other: 'EUR' } },
      { measures: ['Sales'], groupBy: [{ table: 'A', column: 'B\n) EVALUATE' }] },
    ];
    for (const input of bad) {
      expect((await gw.callTool('chart_data', { datasetId: D, ...input })).isError, JSON.stringify(input)).toBe(true);
    }
    expect(queries).toEqual([]);
  });
});

describe('review fixes', () => {
  const date = { table: 'Date', column: 'Date' };

  it('compares 28 and 29 February with 28 February a year earlier, day by day', async () => {
    const { gw, queries } = gatewayAnswering([
      [dax => dax.includes('DATE(2027, 2, 27)'), [
        { '[__start]': '2027-02-27T00:00:00', '[__end]': '2027-02-28T00:00:00', '[__v1]': 1 },
        { '[__start]': '2027-02-28T00:00:00', '[__end]': '2027-03-01T00:00:00', '[__v1]': 2 },
        { '[__start]': '2027-03-01T00:00:00', '[__end]': '2027-03-02T00:00:00', '[__v1]': 3 },
      ]],
      [() => true, [
        { '[__start]': '2028-02-27T00:00:00', '[__end]': '2028-02-28T00:00:00', '[__v1]': 10 },
        { '[__start]': '2028-02-28T00:00:00', '[__end]': '2028-02-29T00:00:00', '[__v1]': 20 },
        { '[__start]': '2028-02-29T00:00:00', '[__end]': '2028-03-01T00:00:00', '[__v1]': 30 },
        { '[__start]': '2028-03-01T00:00:00', '[__end]': '2028-03-02T00:00:00', '[__v1]': 40 },
      ]],
    ]);
    const answer = await chart(gw, {
      measures: ['Sales'],
      time: { column: date, from: '2028-02-27', to: '2028-03-01', grain: 'day' },
      compare: 'previous_year',
    });
    expect(answer.rows.map(row => [row[0], row[2]])).toEqual([
      ['2028-02-27', 1],
      ['2028-02-28', 2],
      ['2028-02-29', 2],
      ['2028-03-01', 3],
    ]);
    // 28 February 2027 is one period in the query, not two.
    expect(queries[1]!.match(/DATE\(2027, 2, 28\), "__end"/g)).toHaveLength(1);
    expect(answer.compare).toEqual({ kind: 'previous_year', from: '2027-02-27', to: '2027-03-01', complete: true });
  });

  it('does not fill periods when Power BI cut the answer short, and says it is incomplete', async () => {
    const many = Array.from({ length: 10_001 }, (_, n) => ({ '[__start]': '2026-01-01T00:00:00', 'P[Name]': `p${n}`, '[__v1]': n }));
    const { gw } = gatewayAnswering([[() => true, many]]);
    const answer = await chart(gw, {
      measures: ['Sales'],
      groupBy: [{ table: 'P', column: 'Name' }],
      time: { column: date, from: '2026-01-01', to: '2026-02-28', grain: 'month' },
      maxRows: 10,
    });
    expect(answer.incomplete).toBe(true);
    expect(answer.truncated).toBe(true);
    expect((answer.time as { gapsFilled: boolean }).gapsFilled).toBe(false);
    // Only rows Power BI returned: no February row was invented.
    expect(answer.rows.every(row => row[0] === '2026-01-01')).toBe(true);
    expect(answer.rows).toHaveLength(10);
    expect((answer.notes as string[])[0]).toMatch(/^Incomplete:/);
  });

  it('does not fill periods when every member in every period would be more than the row limit', async () => {
    const members = Array.from({ length: 2_000 }, (_, n) => ({ '[__start]': '2026-01-01T00:00:00', 'P[Name]': `p${n}`, '[__v1]': n }));
    const { gw } = gatewayAnswering([[() => true, members]]);
    const answer = await chart(gw, {
      measures: ['Sales'],
      groupBy: [{ table: 'P', column: 'Name' }],
      time: { column: date, from: '2026-01-01', to: '2026-12-31', grain: 'month' },
    });
    expect(answer.incomplete).toBe(false);
    expect((answer.time as { gapsFilled: boolean }).gapsFilled).toBe(false);
    expect(answer.rowCount).toBe(2_000);
    expect(answer.rows).toHaveLength(500);
    expect((answer.notes as string[]).join(' ')).toMatch(/Empty periods are left out/);
  });

  it('writes date and decimal members of a top N as values of their own type', async () => {
    const { gw, queries } = gatewayAnswering([
      [dax => dax.startsWith('EVALUATE\nROW'), [{ '[__v1]': 1 }]],
      [dax => dax.includes('TREATAS({DATE'), [{ 'D[Day]': '2025-01-02T00:00:00', '[__v1]': 1 }]],
      [() => true, [{ 'D[Day]': '2026-01-02T00:00:00', '[__v1]': 5 }, { 'D[Day]': '2026-01-03T12:30:00', '[__v1]': 4 }]],
    ]);
    await chart(gw, {
      measures: ['Sales'],
      groupBy: [{ table: 'D', column: 'Day' }],
      time: { column: date, from: '2026-01-01', to: '2026-12-31' },
      topN: 2,
      compare: 'previous_year',
    });
    expect(queries[1]).toContain("NOT ('D'[Day] IN {DATE(2026, 1, 2), DATE(2026, 1, 3) + TIME(12, 30, 0)})");
    expect(queries[2]).toContain("TREATAS({DATE(2026, 1, 2), DATE(2026, 1, 3) + TIME(12, 30, 0)}, 'D'[Day])");

    const decimals = gatewayAnswering([
      [dax => dax.startsWith('EVALUATE\nROW'), [{ '[__v1]': 1 }]],
      [() => true, [{ 'P[Price]': 0.1, '[__v1]': 5 }, { 'P[Price]': 19.95, '[__v1]': 4 }]],
    ]);
    await chart(decimals.gw, { measures: ['Sales'], groupBy: [{ table: 'P', column: 'Price' }], topN: 2 });
    expect(decimals.queries[1]).toContain("NOT ('P'[Price] IN {0.1, 19.95})");

    const tiny = gatewayAnswering([[() => true, [{ 'P[Price]': 1e-9, '[__v1]': 5 }]]]);
    const refused = await tiny.gw.callTool('chart_data', { datasetId: D, measures: ['Sales'], groupBy: [{ table: 'P', column: 'Price' }], topN: 1 });
    expect(refused.isError).toBe(true);
    expect(refused.content[0]?.text).toContain('topN with "Other" or compare needs members');
  });
});
