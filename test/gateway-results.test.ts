// One property, proved through every channel at once: no piece of an instance's key (six characters or more)
// reaches a host result, a thrown error or an audit record. The key has a quote and a backslash, so a form
// that is serialised before it is redacted would show; the upstream echoes the key whole, in fragments, in
// keys, in error bodies and codes, in a redirect's Location and in an over-limit body; the environment holds
// it where a number or a switch was expected.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { FRAGMENT_LENGTH, MAX_REDACT_DEPTH, redactDeep, SecretRedactor } from '../src/errors.js';
import { createPowerbiGateway, type GatewayToolResult } from '../src/gateway.js';
import { BASE, gateway } from './helpers.js';

const KEY = `tnt"a\\kEy-${'Q7'.repeat(10)}-ZZtop-0123456789`;
const FRAGMENT = KEY.slice(0, 12);
const originalEnv = { ...process.env };

beforeEach(() => {
  for (const name of Object.keys(process.env)) {
    if (name.startsWith('POWERBI_')) delete process.env[name];
  }
});

afterEach(() => {
  process.env = { ...originalEnv };
});

/** Every string in a value, object keys included. */
function strings(value: unknown, out: string[] = []): string[] {
  if (typeof value === 'string') out.push(value);
  else if (Array.isArray(value)) value.forEach(entry => strings(entry, out));
  else if (value && typeof value === 'object') {
    for (const [key, entry] of Object.entries(value)) {
      out.push(key);
      strings(entry, out);
    }
  }
  return out;
}

/** The pieces of the key that are found anywhere in `value`, raw or serialised. */
function leaks(value: unknown): string[] {
  const texts = [...strings(value), JSON.stringify(value) ?? ''];
  const found = new Set<string>();
  for (let i = 0; i + FRAGMENT_LENGTH <= KEY.length; i += 1) {
    const piece = KEY.slice(i, i + FRAGMENT_LENGTH);
    if (texts.some(text => text.includes(piece))) found.add(piece);
  }
  return [...found];
}

const json = (body: unknown, status = 200, headers: Record<string, string> = {}) =>
  new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json', ...headers } });

/** The upstream: each dataset id answers through one channel. */
const upstream: typeof fetch = async (input, init) => {
  const url = String(input).split('?')[0] ?? '';
  const path = url.slice(BASE.length);
  if (init?.method === 'POST' && path.endsWith('/executeQueries')) {
    return json({ results: [{ tables: [{ rows: [{ [KEY]: FRAGMENT, '[x]': KEY, [`[${FRAGMENT}]`]: { deeper: [KEY] } }] }] }] });
  }
  if (init?.method === 'POST') {
    return new Response(null, { status: 202, headers: { requestid: FRAGMENT, location: `${BASE}/refreshes/${KEY}` } });
  }
  switch (path) {
    case '/groups':
      return json({ value: [{ id: 'w-echo', name: KEY }, { id: 'w-error', name: FRAGMENT }] });
    case '/reports':
    case '/groups/w-echo/reports':
      return json({ value: [{ id: KEY, name: `report ${KEY}`, webUrl: `https://app.powerbi.com/${FRAGMENT}` }] });
    case '/datasets':
    case '/groups/w-echo/datasets':
      return json({ value: [{ id: 'd1', name: `model ${FRAGMENT}`, configuredBy: KEY }] });
    case '/groups/w-error/reports':
    case '/groups/w-error/datasets':
      return json({ message: `Rejected ${KEY}`, code: FRAGMENT }, 403);
    case '/datasets/echo':
      return json({ configuredBy: FRAGMENT, name: KEY, [KEY]: 1, [`k ${FRAGMENT}`]: { deeper: [FRAGMENT, KEY] } });
    case '/datasets/echo/refreshes':
      return json({ value: [{ requestId: FRAGMENT, status: 'Failed', serviceExceptionJson: `{"errorDescription":"${KEY}"}` }] });
    case '/datasets/echo/refreshSchedule':
      return json({ days: [KEY], times: [FRAGMENT], localTimeZoneId: KEY, enabled: true });
    case '/datasets/error':
      return json({ message: `Rejected ${KEY}`, code: FRAGMENT, details: { [KEY]: FRAGMENT } }, 400);
    case '/datasets/unauthorised':
      return json({ code: FRAGMENT, error: FRAGMENT }, 401);
    case '/datasets/big-error':
      return new Response(`${' '.repeat(70_000)}${KEY}`, { status: 500, headers: { 'content-type': 'text/plain' } });
    case '/datasets/big':
      return new Response(`"${' '.repeat(2_000)}${KEY}"`, { status: 200, headers: { 'content-type': 'application/json' } });
    case '/datasets/redirect':
      return new Response(null, { status: 302, headers: { location: `https://elsewhere.test/${FRAGMENT}?k=${KEY}` } });
    case '/datasets/network':
      throw new TypeError(`fetch failed for ${KEY}`, { cause: Object.assign(new Error(`connect ${FRAGMENT}`), { code: FRAGMENT }) });
    default:
      return json({ message: `no stub ${KEY}` }, 404);
  }
};

describe('no piece of the key leaves an instance', () => {
  it('holds for every channel: results, errors, nested failures and audit records', async () => {
    const records: unknown[] = [];
    const gw = createPowerbiGateway({
      accessToken: KEY,
      baseUrl: BASE,
      fetchImpl: upstream,
      maxAttempts: 1,
      maxResponseBytes: 1_000,
      policy: { enableWrites: true, audit: record => void records.push(record) },
    });
    const results: GatewayToolResult[] = [];
    for (const datasetId of ['echo', 'error', 'unauthorised', 'big-error', 'big', 'redirect', 'network', 'missing']) {
      results.push(await gw.callTool('get_dataset', { datasetId }, { caller: `caller ${KEY}`, requestId: FRAGMENT }));
    }
    const found = await gw.callTool('find', { name: 'e' });
    const history = await gw.callTool('refresh_history', { datasetId: 'echo' });
    results.push(found, history, await gw.callTool('refresh_schedule', { datasetId: 'echo' }));
    results.push(await gw.callTool('query', { datasetId: 'echo', query: `EVALUATE ROW("k", "${KEY}")` }));
    results.push(await gw.callTool('model_columns', { datasetId: 'echo' }));
    results.push(await gw.callTool('summarize', { datasetId: 'echo', measures: [KEY.slice(0, 100)] }));
    results.push(await gw.callTool('list_workspaces', {}), await gw.callTool('list_reports', {}), await gw.callTool('list_datasets', {}));
    results.push(await gw.callTool('refresh_dataset', { datasetId: 'echo' }), await gw.callTool('refresh_dataset', { datasetId: KEY }));
    results.push(await gw.callTool(`get_dataset ${KEY}`, {}), await gw.callTool('get_dataset', { datasetId: 'x', [KEY]: FRAGMENT }));

    expect(results[0]?.isError).toBeUndefined();
    // The workspace that refused is counted, never quoted.
    expect(found.structuredContent).toMatchObject({ workspacesFailed: 1, complete: false });
    expect((history.structuredContent as { refreshes: Array<{ failed: boolean }> }).refreshes[0]?.failed).toBe(true);
    expect(records.length).toBeGreaterThan(10);
    expect(leaks(results)).toEqual([]);
    expect(leaks(records)).toEqual([]);
  });

  it('holds for errors about the environment, with or without an instance', async () => {
    const answers: unknown[] = [];
    for (const name of ['POWERBI_ENABLE_WRITES', 'POWERBI_DISABLED_TOOLS', 'POWERBI_TIMEOUT_MS', 'POWERBI_MAX_CONCURRENCY', 'POWERBI_MAX_RESPONSE_BYTES']) {
      process.env[name] = KEY;
      try {
        // Without a host policy the environment applies: the bad value fails at creation or at the call.
        const gw = createPowerbiGateway({ accessToken: KEY, baseUrl: BASE, fetchImpl: upstream });
        answers.push(await gw.callTool('refresh_dataset', { datasetId: 'x' }));
      } catch (error) {
        answers.push((error as Error).message);
      }
      delete process.env[name];
    }
    expect(answers.filter(answer => typeof answer === 'string' || (answer as GatewayToolResult).isError)).toHaveLength(5);
    expect(leaks(answers)).toEqual([]);
  });
});

describe('redactDeep', () => {
  it('replaces anything deeper than its limit, strings at the limit included, and redacts what is above it', () => {
    const redactor = new SecretRedactor().addSecret(KEY);
    let value: unknown = KEY;
    for (let i = 0; i < MAX_REDACT_DEPTH; i += 1) value = [value];
    // The string sits at depth MAX_REDACT_DEPTH: redacted, not replaced.
    expect(JSON.stringify(redactDeep(value, redactor))).toContain('‹redacted›');
    expect(JSON.stringify(redactDeep([value], redactor))).toContain('[nested too deep]');
    expect(leaks(redactDeep([value], redactor))).toEqual([]);
  });
});

describe('the data in the text block', () => {
  it('carries the redacted structured content as compact JSON after the summary', async () => {
    const gw = createPowerbiGateway({ accessToken: KEY, baseUrl: BASE, fetchImpl: upstream, maxAttempts: 1 });
    const result = await gw.callTool('get_dataset', { datasetId: 'echo' });
    expect(result.isError).toBeUndefined();
    expect(result.content).toHaveLength(1);
    const [summary, data, ...rest] = result.content[0]!.text.split('\n\n');
    expect(summary).not.toBe('');
    expect(summary).not.toContain('{');
    expect(rest).toEqual([]);
    expect(data).toBe(JSON.stringify(result.structuredContent));
    expect(data).not.toContain('\n');
    expect(data).toContain('‹redacted›');
    expect(leaks(result)).toEqual([]);
  });

  it('gives a client that reads only the text the data', async () => {
    const { gw } = gateway({ [`GET ${BASE}/datasets/7`]: { body: { id: '7', name: 'Testvare Blå' } } });
    const result = await gw.callTool('get_dataset', { datasetId: '7' });
    expect(result.isError, result.content[0]?.text).toBeUndefined();
    expect(result.content[0]!.text).toContain('"name":"Testvare Blå"');
    expect(result.content[0]!.text.endsWith(JSON.stringify(result.structuredContent))).toBe(true);
  });

  it('leaves error results with their text only', async () => {
    const gw = createPowerbiGateway({ accessToken: KEY, baseUrl: BASE, fetchImpl: upstream, maxAttempts: 1 });
    const result = await gw.callTool('get_dataset', { datasetId: 'error' });
    expect(result.isError).toBe(true);
    expect(result.structuredContent).toBeUndefined();
    expect(result.content[0]!.text).not.toContain('\n\n{');
  });
});
