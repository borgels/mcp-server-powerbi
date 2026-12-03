// Answers in a fixed form (outputSchema): every tool maps Power BI's response into its form, lists it on the MCP
// server and in the gateway catalog, and returns its data as structuredContent in that form. An answer that does not
// fit is never refused: it goes on as text only.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { powerbiGatewayTools, powerbiToolCatalog } from '../src/gateway.js';
import { POWERBI_TOOLS, mcpToolResult, OUTPUT_NOT_IN_FORM_NOTE } from '../src/tools/powerbi.js';
import { BASE, connect, gateway, texts } from './helpers.js';

const originalEnv = { ...process.env };

beforeEach(() => {
  for (const name of Object.keys(process.env)) {
    if (name.startsWith('POWERBI_')) delete process.env[name];
  }
});

afterEach(() => {
  process.env = { ...originalEnv };
});

const DATASET_ID = '0b4e2c1a-1111-4222-8333-444455556666';
const DATASET = {
  id: DATASET_ID,
  name: 'Sales',
  configuredBy: 'analyst@samplefoods.test',
  isRefreshable: true,
  isEffectiveIdentityRequired: true,
  targetStorageMode: 'Abf',
  createdDate: '2026-11-02T08:15:00.000Z',
  webUrl: 'https://app.powerbi.com/datasets/x',
  addRowsAPIEnabled: false,
};
const IN_FORM = {
  id: DATASET_ID,
  name: 'Sales',
  workspaceId: null,
  configuredBy: 'analyst@samplefoods.test',
  isRefreshable: true,
  hasRowLevelSecurity: true,
  targetStorageMode: 'Abf',
  createdDate: '2026-11-02T08:15:00.000Z',
  webUrl: 'https://app.powerbi.com/datasets/x',
};
const ROUTES = { [`GET ${BASE}/datasets/${DATASET_ID}`]: { body: DATASET } };

describe('the form', () => {
  it('is declared as a strict object schema on every tool, without format or $schema', () => {
    for (const tool of powerbiGatewayTools) {
      expect(tool.outputSchema?.type, tool.name).toBe('object');
      expect(tool.outputSchema?.additionalProperties, tool.name).toBe(false);
      expect(JSON.stringify(tool.outputSchema), tool.name).not.toMatch(/"format"|\$schema/);
      expect(powerbiToolCatalog.find(t => t.name === tool.name)?.outputSchema).toEqual(tool.outputSchema);
    }
  });
});

describe('the gateway', () => {
  it('returns the data in the form as structuredContent and as text', async () => {
    const { gw } = gateway(ROUTES);
    const result = await gw.callTool('get_dataset', { datasetId: DATASET_ID });
    expect(result.isError).toBeUndefined();
    expect(result.structuredContent).toEqual(IN_FORM);
    const tool = POWERBI_TOOLS.find(t => t.name === 'powerbi_get_dataset')!;
    expect(tool.outputSchema!.safeParse(result.structuredContent).success).toBe(true);
    expect(texts(result)[0]).toContain(JSON.stringify(IN_FORM));
  });

  it('keeps the form for a field the vendor did not give: null, never left out', async () => {
    const { gw } = gateway({ [`GET ${BASE}/datasets/${DATASET_ID}`]: { body: {} } });
    const result = await gw.callTool('get_dataset', { datasetId: DATASET_ID });
    expect(result.structuredContent).toEqual({
      id: DATASET_ID,
      name: null,
      workspaceId: null,
      configuredBy: null,
      isRefreshable: null,
      hasRowLevelSecurity: null,
      targetStorageMode: null,
      createdDate: null,
      webUrl: null,
    });
  });
});

describe('the MCP server', () => {
  it('lists the form and returns structuredContent the SDK client checks against it', async () => {
    const { mcpClient } = await connect(ROUTES);
    const { tools } = await mcpClient.listTools();
    for (const tool of tools) expect(tool.outputSchema?.type, tool.name).toBe('object');
    const result = await mcpClient.callTool({ name: 'powerbi_get_dataset', arguments: { datasetId: DATASET_ID } });
    expect(result.isError).toBeFalsy();
    expect(result.structuredContent).toEqual(IN_FORM);
    expect(texts(result)[0]).toBe(JSON.stringify(IN_FORM));
  });

  it('passes an answer that does not fit on as text only, never refused', () => {
    const tool = POWERBI_TOOLS.find(t => t.name === 'powerbi_get_dataset')!;
    const wrong = { ...IN_FORM, isRefreshable: 'yes' };
    const result = mcpToolResult(tool, wrong);
    expect(result).not.toHaveProperty('structuredContent');
    expect(result.isError).toBe(true);
    expect(texts(result)[0]).toBe(OUTPUT_NOT_IN_FORM_NOTE);
    expect(texts(result)[1]).toBe(JSON.stringify(wrong));
  });
});
