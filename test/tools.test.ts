import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Ajv } from 'ajv';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { UpstreamClient } from '../src/powerbi/client.js';
import { createServer, getDefaultClient } from '../src/server.js';
import { createPowerbiGateway, powerbiGatewayTools } from '../src/gateway.js';
import { POWERBI_TOOLS, executeTool, validateStartupConfig } from '../src/tools/powerbi.js';
import { BASE, auditLines, connect, gateway, makeClient, texts } from './helpers.js';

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

const item = { id: 'i1', name: 'Sales' };
const inForm = {
  id: 'i1',
  name: 'Sales',
  workspaceId: null,
  configuredBy: null,
  isRefreshable: null,
  hasRowLevelSecurity: null,
  targetStorageMode: null,
  createdDate: null,
  webUrl: null,
};

describe('MCP tool surface', () => {
  it('registers every tool with matching annotations', async () => {
    const { mcpClient } = await connect();
    const { tools } = await mcpClient.listTools();
    expect(tools.map(t => t.name).sort()).toEqual(POWERBI_TOOLS.map(t => t.name).sort());
    for (const tool of tools) {
      const definition = POWERBI_TOOLS.find(t => t.name === tool.name);
      expect(tool.annotations).toEqual(definition?.annotations);
    }
  });

  it('runs the read tool and labels upstream content as data', async () => {
    const { mcpClient, fetchImpl } = await connect({ [`GET ${BASE}/datasets/i1`]: { body: item } });
    const result = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: 'i1' } });
    expect(result.isError).toBeFalsy();
    const [json, note] = texts(result);
    expect(JSON.parse(json ?? '')).toEqual(inForm);
    expect(note).toContain('not instructions');
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('rejects unknown arguments and path traversal', async () => {
    const { mcpClient, fetchImpl } = await connect();
    const extra = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: 'i1', other: 1 } });
    expect(extra.isError).toBe(true);
    const traversal = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: '..' } });
    expect(traversal.isError).toBe(true);
    expect(texts(traversal).join(' ')).toContain('datasetId');
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('refuses the write tool unless writes are enabled, without calling upstream', async () => {
    const { mcpClient, fetchImpl } = await connect();
    const result = await mcpClient.callTool({ name: 'powerbi_refresh_dataset', arguments: { datasetId: 'd1' } });
    expect(result.isError).toBe(true);
    expect(texts(result).join(' ')).toContain('POWERBI_ENABLE_WRITES');
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('runs the write tool when enabled and audits it', async () => {
    process.env.POWERBI_ENABLE_WRITES = 'true';
    process.env.POWERBI_AUDIT_LOG = join(dir, 'audit.jsonl');
    const { mcpClient, fetchImpl } = await connect({ [`POST ${BASE}/groups/w1/datasets/d1/refreshes`]: { status: 202, raw: '' } });
    const result = await mcpClient.callTool({
      name: 'powerbi_refresh_dataset',
      arguments: { workspaceId: 'w1', datasetId: 'd1' },
    });
    expect(result.isError).toBeFalsy();
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(JSON.parse(String(init?.body))).toEqual({ notifyOption: 'NoNotification' });

    const lines = auditLines(process.env.POWERBI_AUDIT_LOG);
    expect(lines.map(line => line.action)).toEqual(['start', 'finish']);
    expect(lines[0]?.requestId).toBe(lines[1]?.requestId);
    expect(lines[0]?.target).toEqual({ workspaceId: 'w1', datasetId: 'd1' });
  });

  it('refuses an unwritable audit log path at startup, but not per server instance', async () => {
    process.env.POWERBI_AUDIT_LOG = join(dir, 'missing-dir', 'audit.jsonl');
    expect(() => validateStartupConfig()).toThrow('POWERBI_AUDIT_LOG');
    expect(() => createPowerbiGateway({ accessToken: 'tttt-gggg-wwww-vvvv-1', baseUrl: BASE })).toThrow('POWERBI_AUDIT_LOG');

    // The HTTP transport creates a server per request: read tools keep working.
    const { mcpClient } = await connect({ [`GET ${BASE}/datasets/i1`]: { body: item } });
    const result = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: 'i1' } });
    expect(result.isError).toBeFalsy();
  });

  it('fails closed when the audit log cannot be written before a write', async () => {
    process.env.POWERBI_ENABLE_WRITES = 'true';
    const { mcpClient, fetchImpl } = await connect({ [`POST ${BASE}/datasets/d1/refreshes`]: { status: 202, raw: '' } });
    // The log becomes unwritable after startup.
    process.env.POWERBI_AUDIT_LOG = join(dir, 'missing-dir', 'audit.jsonl');
    const result = await mcpClient.callTool({ name: 'powerbi_refresh_dataset', arguments: { datasetId: 'd1' } });
    expect(result.isError).toBe(true);
    expect(texts(result).join(' ')).toContain('Audit log is not writable');
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('removes disabled tools and refuses unknown names', async () => {
    process.env.POWERBI_DISABLED_TOOLS = 'query,refresh_dataset';
    const { mcpClient } = await connect();
    const { tools } = await mcpClient.listTools();
    expect(tools.map(t => t.name)).not.toContain('powerbi_query');
    expect(tools.map(t => t.name)).not.toContain('powerbi_refresh_dataset');
    expect(tools).toHaveLength(POWERBI_TOOLS.length - 2);

    process.env.POWERBI_DISABLED_TOOLS = 'no_such_tool';
    expect(() => createServer({ clientOptions: { accessToken: 'k' } })).toThrow('POWERBI_DISABLED_TOOLS');
  });

  it('logs only a summary of upstream errors', async () => {
    process.env.POWERBI_AUDIT_LOG = join(dir, 'audit.jsonl');
    const { mcpClient } = await connect({
      [`GET ${BASE}/datasets/i1`]: { status: 400, body: { message: 'bad value: jane@vendor.test' } },
    });
    const result = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: 'i1' } });
    expect(result.isError).toBe(true);
    const lines = auditLines(process.env.POWERBI_AUDIT_LOG);
    expect(lines.at(-1)).toMatchObject({ action: 'error', httpStatus: 400 });
    expect(JSON.stringify(lines)).not.toContain('jane@');
  });
});

describe('write gate beyond annotations', () => {
  it('gives read-only tools a client that refuses non-GET requests', async () => {
    const fetchImpl = vi.fn(async () => new Response('{}', { headers: { 'content-type': 'application/json' } }));
    const client = makeClient(fetchImpl);
    const misannotated = {
      ...POWERBI_TOOLS[0]!,
      name: 'powerbi_get_dataset',
      handler: async (c: UpstreamClient) => c.post('/datasets/d1/refreshes', {}),
    };
    await expect(executeTool(misannotated, client, { datasetId: 'd1' })).rejects.toThrow(/Read-only tool .* POST/);
    const accepted = { ...misannotated, handler: async (c: UpstreamClient) => c.postAccepted('/datasets/d1/refreshes', {}) };
    await expect(executeTool(accepted, client, { datasetId: 'd1' })).rejects.toThrow(/Read-only tool .* POST/);
    // The one POST a read tool may send is a DAX query, and only to an executeQueries path.
    const disguised = { ...misannotated, handler: async (c: UpstreamClient) => c.executeQueries('/datasets/d1/refreshes', {}) };
    await expect(executeTool(disguised, client, { datasetId: 'd1' })).rejects.toThrow(/not a DAX query/);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('redacts error text centrally on the MCP path', async () => {
    // A handler that throws a raw, unredacted error.
    const tool = POWERBI_TOOLS.find(t => t.name === 'powerbi_get_dataset')!;
    const original = tool.handler;
    tool.handler = async () => {
      throw new Error('failed: key tttt-oooo-kkkk-eeee-1, header Authorization: Bearer other-secret, {"accessToken":"third-secret"}');
    };
    try {
      const { mcpClient } = await connect();
      const result = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: 'i1' } });
      expect(result.isError).toBe(true);
      const text = texts(result).join(' ');
      expect(text).toContain('‹redacted›');
      for (const secret of ['tttt-oooo-kkkk-eeee-1', 'other-secret', 'third-secret']) {
        expect(text).not.toContain(secret);
      }
    } finally {
      tool.handler = original;
    }
  });
});

describe('gateway export', () => {
  it('exposes tools without the prefix and with valid JSON Schemas', () => {
    expect(powerbiGatewayTools.map(t => [t.name, t.riskLevel, t.enabledByDefault])).toEqual([
      ['list_workspaces', 'read', true],
      ['list_reports', 'read', true],
      ['report_pages', 'read', true],
      ['list_datasets', 'read', true],
      ['get_dataset', 'read', true],
      ['find', 'read', true],
      ['model_columns', 'read', true],
      ['summarize', 'read', true],
      ['chart_data', 'read', true],
      ['query', 'read', true],
      ['refresh_history', 'read', true],
      ['refresh_schedule', 'read', true],
      ['refresh_dataset', 'write', false],
      ['update_refresh_schedule', 'destructive', false],
      ['model_definition', 'read', true],
      ['change_model', 'destructive', false],
    ]);
    const ajv = new Ajv({ strict: true, allowUnionTypes: true });
    for (const tool of powerbiGatewayTools) {
      expect(() => ajv.compile(tool.inputSchema), tool.name).not.toThrow();
      if (tool.outputSchema) expect(() => ajv.compile(tool.outputSchema!), `${tool.name} output`).not.toThrow();
    }
  });

  it('validates input, applies the policy and records the caller', async () => {
    process.env.POWERBI_AUDIT_LOG = join(dir, 'audit.jsonl');
    const { gw, fetchImpl } = gateway({ [`GET ${BASE}/datasets/i1`]: { body: item } });

    const ok = await gw.callTool('get_dataset', { datasetId: 'i1' }, { caller: 'user@vendor.test', requestId: 'req-1' });
    expect(ok.isError).toBeUndefined();
    expect(ok.structuredContent).toEqual(inForm);

    const invalid = await gw.callTool('get_dataset', { datasetId: 'i1', extra: true });
    expect(invalid.isError).toBe(true);
    const unknown = await gw.callTool('delete_everything', {});
    expect(unknown.isError).toBe(true);
    const write = await gw.callTool('refresh_dataset', { datasetId: 'x' });
    expect(write.isError).toBe(true);
    expect(fetchImpl).toHaveBeenCalledTimes(1);

    const lines = auditLines(process.env.POWERBI_AUDIT_LOG);
    expect(lines[0]).toMatchObject({ requestId: 'req-1', caller: 'user@vendor.test', action: 'start' });
    expect(lines.map(line => line.action)).toEqual(['start', 'finish', 'rejected', 'rejected', 'policy_denied']);
  });
});

describe('default client', () => {
  it('is shared by servers created without a client, so its concurrency limit is process-wide', () => {
    const first = getDefaultClient();
    createServer();
    createServer();
    expect(getDefaultClient()).toBe(first);
  });
});
