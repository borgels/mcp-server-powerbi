import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setFlagsFromString } from 'node:v8';
import { runInNewContext } from 'node:vm';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { API_KEY_HEADER, PowerbiClient } from '../src/powerbi/client.js';
import { createPowerbiGateway, powerbiGatewayTools, powerbiToolCatalog, type GatewayJsonObject } from '../src/gateway.js';
import { POWERBI_TOOLS } from '../src/tools/powerbi.js';
import { BASE, auditLines, connect, stubFetch, texts } from './helpers.js';
import { definitionAnswer, FABRIC } from './model-fixture.js';

const originalEnv = { ...process.env };
let dir: string;

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'powerbi-mcp-'));
  for (const name of Object.keys(process.env)) {
    if (name.startsWith('POWERBI_')) {
      delete process.env[name];
    }
  }
});

afterEach(() => {
  process.env = { ...originalEnv };
  rmSync(dir, { recursive: true, force: true });
});

/** Placeholder credentials, built at runtime: long enough to be redacted by value. */
const fakeKey = (label: string) => `${label}-${'x'.repeat(12)}`;
// Keys with no piece of six characters in common: the redactor also removes any such piece of its own key.
const KEY_A = 'alpha-0123456789-kq';
const KEY_B = 'bravo-zyxwvutsrq-MP';
const ENV_KEY = 'envkey-ABCDEFGHIJ-77';

/** Upstream that answers every request with an error body echoing `echo`. */
function echoingFetch(echo: string) {
  return vi.fn(
    async () =>
      new Response(`upstream rejected credentials ${echo}`, { status: 400, headers: { 'content-type': 'text/plain' } }),
  ) as unknown as typeof fetch;
}

function headersOf(init?: RequestInit): Record<string, string> {
  return (init?.headers ?? {}) as Record<string, string>;
}

describe('explicit gateway credentials', () => {
  it('requires accessToken, defaults the base URL to Power BI and ignores the environment', async () => {
    process.env.POWERBI_ACCESS_TOKEN = ENV_KEY;
    process.env.POWERBI_BASE_URL = 'http://127.0.0.1:9/v1';

    expect(() => createPowerbiGateway({ baseUrl: BASE } as never)).toThrow(/requires options\.accessToken/);
    expect(() => createPowerbiGateway({ accessToken: '  ', baseUrl: BASE })).toThrow(/requires options\.accessToken/);
    expect(() => createPowerbiGateway(undefined as never)).toThrow(/requires options\.accessToken/);
    expect(() => createPowerbiGateway({ accessToken: KEY_A, baseUrl: ' ' })).toThrow(/baseUrl/);
    expect(() => createPowerbiGateway({ accessToken: KEY_A, baseUrl: 'https://api.elsewhere.test/v1' })).toThrow(/api\.powerbi\.com/);

    const fetchImpl = stubFetch({ [`GET https://api.powerbi.com/v1.0/myorg/datasets/i1`]: { body: { id: 'i1' } } });
    const gw = createPowerbiGateway({ accessToken: KEY_A, fetchImpl: fetchImpl as unknown as typeof fetch });
    expect((await gw.callTool('get_dataset', { datasetId: 'i1' })).isError).toBeUndefined();
  });

  it('never reads credential variables from process.env, even when they are set', async () => {
    const reads = new Set<string>();
    const env = { ...process.env, POWERBI_BASE_URL: BASE, POWERBI_ACCESS_TOKEN: ENV_KEY };
    process.env = new Proxy(env, {
      get(target, property, receiver) {
        if (typeof property === 'string') {
          reads.add(property);
        }
        return Reflect.get(target, property, receiver);
      },
    });

    expect(() => createPowerbiGateway({ baseUrl: BASE } as never)).toThrow(/requires options\.accessToken/);

    const fetchImpl = stubFetch({ [`GET ${BASE}/datasets/i1`]: { body: { id: 'i1' } } });
    const gw = createPowerbiGateway({ accessToken: KEY_A, baseUrl: BASE, fetchImpl: fetchImpl as unknown as typeof fetch });
    const result = await gw.callTool('get_dataset', { datasetId: 'i1' });
    expect(result.isError).toBeUndefined();
    expect(headersOf(fetchImpl.mock.calls[0]?.[1])[API_KEY_HEADER]).toBe(`Bearer ${KEY_A}`);

    expect(reads.has('POWERBI_ACCESS_TOKEN')).toBe(false);
    expect(reads.has('POWERBI_BASE_URL')).toBe(false);
  });

  it('still reads credentials from the environment in the standalone client', async () => {
    process.env.POWERBI_ACCESS_TOKEN = ENV_KEY;
    process.env.POWERBI_BASE_URL = BASE;
    const fetchImpl = vi.fn(async () => Response.json({})) as unknown as typeof fetch & ReturnType<typeof vi.fn>;
    await new PowerbiClient({ fetchImpl }).get('/datasets/1');
    expect(headersOf(fetchImpl.mock.calls[0]?.[1] as RequestInit)[API_KEY_HEADER]).toBe(`Bearer ${ENV_KEY}`);
  });
});

describe('per-instance redaction', () => {
  it('redacts each instance’s own key in its tool results', async () => {
    const a = createPowerbiGateway({ accessToken: KEY_A, baseUrl: BASE, fetchImpl: echoingFetch(KEY_A) });
    const b = createPowerbiGateway({ accessToken: KEY_B, baseUrl: BASE, fetchImpl: echoingFetch(KEY_B) });

    const resultA = texts(await a.callTool('get_dataset', { datasetId: 'i1' })).join(' ');
    const resultB = texts(await b.callTool('get_dataset', { datasetId: 'i1' })).join(' ');
    // The echoing error body is never read into the result; the key is not there in any form.
    expect(resultA).not.toContain(KEY_A);
    expect(resultB).not.toContain(KEY_B);
  });

  it('keeps redactors separate: an instance holds only its own secrets', () => {
    const a = new PowerbiClient({ accessToken: KEY_A, baseUrl: BASE, credentialEnv: {} });
    const b = new PowerbiClient({ accessToken: KEY_B, baseUrl: BASE, credentialEnv: {} });
    expect(a.redactor.hasSecret(KEY_A)).toBe(true);
    expect(a.redactor.hasSecret(KEY_B)).toBe(false);
    expect(b.redactor.hasSecret(KEY_B)).toBe(true);
    expect(b.redactor.hasSecret(KEY_A)).toBe(false);
    // B neither knows nor needs A's key: its text is only redacted for its own.
    expect(b.redactor.redact(`a=${KEY_A} b ${KEY_B}`)).toBe(`a=${KEY_A} b ‹redacted›`);
  });

  it('does not accumulate keys of earlier instances', () => {
    for (let index = 0; index < 200; index += 1) {
      createPowerbiGateway({ accessToken: `short-lived-key-${index}`, baseUrl: BASE });
    }
    const fresh = new PowerbiClient({ accessToken: KEY_A, baseUrl: BASE, credentialEnv: {} });
    expect(fresh.redactor.redact('short-lived-key-7')).toBe('short-lived-key-7');
  });

  it('redacts audit records with the key of the instance that ran the call', async () => {
    process.env.POWERBI_AUDIT_LOG = join(dir, 'audit.jsonl');
    const failing = (key: string) =>
      vi.fn(async () => {
        throw new TypeError(`connection refused while sending ${key}`);
      }) as unknown as typeof fetch;
    const a = createPowerbiGateway({ accessToken: KEY_A, baseUrl: BASE, fetchImpl: failing(KEY_A), maxAttempts: 1 });
    const b = createPowerbiGateway({ accessToken: KEY_B, baseUrl: BASE, fetchImpl: failing(KEY_B), maxAttempts: 1 });
    await a.callTool('get_dataset', { datasetId: 'i1' }, { requestId: 'a' });
    await b.callTool('get_dataset', { datasetId: 'i1' }, { requestId: 'b' });

    const errors = auditLines(process.env.POWERBI_AUDIT_LOG).filter(line => line.action === 'error');
    expect(errors.map(line => line.requestId)).toEqual(['a', 'b']);
    const log = JSON.stringify(errors);
    expect(log).not.toContain(KEY_A);
    expect(log).not.toContain(KEY_B);
  });

  it('redacts with the server client’s key on the MCP path', async () => {
    const tool = POWERBI_TOOLS.find(t => t.name === 'powerbi_get_dataset')!;
    const original = tool.handler;
    tool.handler = async () => {
      throw new Error('failed with tttt-oooo-kkkk-eeee-1');
    };
    try {
      const { mcpClient } = await connect();
      const result = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: 'i1' } });
      expect(texts(result).join(' ')).not.toContain('tttt-oooo-kkkk-eeee-1');
    } finally {
      tool.handler = original;
    }
  });

  it('lets a dropped instance and its key be garbage collected', async () => {
    setFlagsFromString('--expose-gc');
    const gc = runInNewContext('gc') as () => void;
    let gateway: ReturnType<typeof createPowerbiGateway> | undefined = createPowerbiGateway({
      accessToken: fakeKey('collectable'),
      baseUrl: BASE,
    });
    const ref = new WeakRef(gateway);
    gateway = undefined;
    for (let attempt = 0; attempt < 10 && ref.deref(); attempt += 1) {
      await new Promise(resolve => setImmediate(resolve));
      gc();
    }
    expect(ref.deref()).toBeUndefined();
  });
});

/** Sample input per tool, used to check each tool's declared upstream requests. */
const SAMPLE_INPUTS: Record<string, GatewayJsonObject> = {
  list_workspaces: { nameContains: 'sales' },
  list_reports: { workspaceId: 'w1' },
  report_pages: { workspaceId: 'w1', reportId: 'r1' },
  list_datasets: {},
  get_dataset: { workspaceId: 'w1', datasetId: 'd1' },
  find: { name: 'sales' },
  model_columns: { datasetId: 'd1' },
  summarize: { workspaceId: 'w1', datasetId: 'd1', measures: ['Sales Amount'] },
  chart_data: { workspaceId: 'w1', datasetId: 'd1', measures: ['Sales Amount'], groupBy: [{ table: 'Geo', column: 'Country' }] },
  query: { datasetId: 'd1', query: 'EVALUATE ROW("x", 1)' },
  refresh_history: { workspaceId: 'w1', datasetId: 'd1' },
  refresh_schedule: { datasetId: 'd1' },
  refresh_dataset: { workspaceId: 'w1', datasetId: 'd1' },
  update_refresh_schedule: { workspaceId: 'w1', datasetId: 'd1', enabled: true },
  model_definition: { workspaceId: 'w1', datasetId: 'd1' },
  change_model: { workspaceId: 'w1', datasetId: 'd1', items: [{ action: 'create_measure', table: 'Sales', name: 'Margin', expression: 'DIVIDE([Gross Profit], [Revenue])' }] },
};

/** The POSTs a read tool may make: a DAX query, and reading a model definition. */
const isExecuteQueries = (path: string) => /\/executeQueries$|\/getDefinition$/.test(path);

describe('tool catalog', () => {
  it('lists every registered tool, matching the gateway definitions', async () => {
    expect(powerbiToolCatalog.map(entry => entry.name)).toEqual(powerbiGatewayTools.map(tool => tool.name));
    for (const entry of powerbiToolCatalog) {
      const { upstream, broad, ...definition } = entry;
      expect(typeof broad).toBe('boolean');
      if (broad) expect(entry.riskLevel).toBe('read');
      expect(definition).toEqual(powerbiGatewayTools.find(tool => tool.name === entry.name));
      expect(upstream.length).toBeGreaterThan(0);
      for (const operation of upstream) {
        expect(operation.access === 'read' ? operation.method === 'GET' || isExecuteQueries(operation.path) : true).toBe(true);
        if (entry.riskLevel === 'read') {
          expect(operation.access).toBe('read');
        }
      }
    }

    const { mcpClient } = await connect();
    const { tools } = await mcpClient.listTools();
    expect(tools.map(tool => tool.name).sort()).toEqual(
      powerbiToolCatalog.map(entry => `powerbi_${entry.name}`).sort(),
    );
    for (const tool of tools) {
      const entry = powerbiToolCatalog.find(e => `powerbi_${e.name}` === tool.name)!;
      expect(entry.title).toBe(tool.title);
      expect(entry.description).toBe(tool.description);
      expect(Object.keys(entry.inputSchema.properties as object).sort()).toEqual(
        Object.keys(tool.inputSchema.properties ?? {}).sort(),
      );
    }
  });

  it('is deeply frozen', () => {
    expect(Object.isFrozen(powerbiToolCatalog)).toBe(true);
    const visit = (value: unknown) => {
      if (typeof value === 'object' && value !== null) {
        expect(Object.isFrozen(value)).toBe(true);
        Object.values(value).forEach(visit);
      }
    };
    visit(powerbiToolCatalog);
    expect(() => {
      (powerbiToolCatalog[0] as { name: string }).name = 'changed';
    }).toThrow(TypeError);
  });

  it('declares exactly the upstream requests each tool makes', async () => {
    process.env.POWERBI_ENABLE_WRITES = 'true';
    for (const entry of powerbiToolCatalog) {
      const input = SAMPLE_INPUTS[entry.name];
      expect(input, `sample input for ${entry.name}`).toBeDefined();
      const fetchImpl = vi.fn(async (url: string) =>
        String(url).includes('/getDefinition')
          ? Response.json(definitionAnswer())
          : String(url).includes('/updateDefinition')
            ? new Response(null, { status: 200 })
            : Response.json({ value: [], results: [{ tables: [{ rows: [] }] }] }),
      );
      const gw = createPowerbiGateway({ accessToken: KEY_A, baseUrl: BASE, fetchImpl: fetchImpl as unknown as typeof fetch });
      const result = await gw.callTool(entry.name, input!);
      expect(result.isError, texts(result).join(' ')).toBeUndefined();

      const declared = entry.upstream.map(op => ({
        api: op.api ?? 'powerbi',
        method: op.method,
        path: op.path.replace(/\{(\w+)\}/g, (_, name: string) => encodeURIComponent(String(input![name] ?? ''))),
      }));
      const made = (fetchImpl.mock.calls as unknown as Array<[string, RequestInit]>).map(([url, init]) => {
        const fabric = String(url).startsWith(FABRIC);
        return {
          api: fabric ? 'fabric' : 'powerbi',
          method: init.method,
          path: new URL(url).pathname.slice(new URL(fabric ? FABRIC : BASE).pathname.length),
        };
      });
      for (const request of made) {
        expect(declared, `${entry.name} made ${request.method} ${request.path}`).toContainEqual(request);
      }
    }
  });
});
