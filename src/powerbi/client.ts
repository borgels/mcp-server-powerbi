import { ConfigError, readEnvBoolean, readEnvInteger, readEnvString, type Env } from '../config-env.js';
import { classifyDaxError, PowerbiHttpError, type DaxErrorClass, describeUrl, parseRetryAfterMs, requestIdFrom, SecretRedactor, UpstreamRedirectError } from '../errors.js';
import { USER_AGENT } from '../version.js';

export interface PowerbiClientOptions {
  /**
   * A Microsoft Entra access token for the Power BI REST API, issued to one
   * person with delegated permissions (Workspace.Read.All, Report.Read.All,
   * Dataset.Read.All, and Dataset.ReadWrite.All for refreshes). Sent as
   * `Authorization: Bearer`. The person's own rights in Power BI and the
   * model's row-level security apply. The host renews it; this server never
   * sees a refresh token. When omitted, read from POWERBI_ACCESS_TOKEN in
   * `credentialEnv`.
   */
  accessToken?: string;
  /** API base URL (default https://api.powerbi.com/v1.0/myorg). When omitted, read from POWERBI_BASE_URL in `credentialEnv`. */
  baseUrl?: string;
  /**
   * Where omitted credentials (accessToken, baseUrl) are read from. Defaults to
   * process.env for the standalone server. The gateway passes `{}`, so an
   * embedded instance only ever uses the credentials it was given.
   */
  credentialEnv?: Env;
  fetchImpl?: typeof fetch;
  /** Per-attempt timeout covering headers and body (default 30 s, env POWERBI_TIMEOUT_MS). */
  timeoutMs?: number;
  /** Maximum number of concurrent upstream requests from this client (default 4, env POWERBI_MAX_CONCURRENCY). */
  maxConcurrency?: number;
  /** Largest successful response body read, in bytes (default 10 MB, env POWERBI_MAX_RESPONSE_BYTES). */
  maxResponseBytes?: number;
  /** Total attempts for idempotent GETs on 429/502/503/504 and transient network errors (default 3). */
  maxAttempts?: number;
  /** Base delay of the exponential backoff between retries (default 500 ms). */
  retryBaseDelayMs?: number;
  /**
   * Total time one call may spend waiting between retries (default 10 s). A
   * Retry-After that does not fit in the remaining budget is not waited for;
   * the response is returned to the caller instead.
   */
  retryBudgetMs?: number;
  /** Allow a base URL outside UPSTREAM_HOST_SUFFIXES (env POWERBI_ALLOW_CUSTOM_BASE_URL=true). */
  allowCustomBaseUrl?: boolean;
  /**
   * Fabric REST API base URL, for reading and writing model definitions (default https://api.fabric.microsoft.com/v1).
   * When omitted, read from POWERBI_FABRIC_BASE_URL in `credentialEnv`. Checked like baseUrl.
   */
  fabricBaseUrl?: string;
  /** Most time spent waiting for one long-running Fabric operation (default 120 s). */
  operationBudgetMs?: number;
  /** Injectable for tests. */
  sleep?: (ms: number) => Promise<void>;
}

export type QueryValue = string | number | boolean | null | undefined;

type HttpMethod = 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE';

/** Header that carries the access token ("Authorization: Bearer ..."); error text redaction follows it. */
export const API_KEY_HEADER = 'Authorization';

/** The Power BI REST API for the signed-in person (Microsoft's documented host and path). */
export const DEFAULT_BASE_URL = 'https://api.powerbi.com/v1.0/myorg';

/**
 * Hosts the access token may be sent to (exact host or any subdomain).
 * Loopback http is always allowed for local mocks.
 */
export const UPSTREAM_HOST_SUFFIXES: readonly string[] = ['api.powerbi.com', 'api.fabric.microsoft.com'];

/**
 * The Fabric REST API, where a semantic model's definition is read and written
 * (https://learn.microsoft.com/en-us/rest/api/fabric/semanticmodel/items). It takes the same delegated access token
 * as the Power BI REST API (resource https://analysis.windows.net/powerbi/api).
 */
export const DEFAULT_FABRIC_BASE_URL = 'https://api.fabric.microsoft.com/v1';

/**
 * The only POST a read-only tool may send: a DAX query (executeQueries), with
 * or without a workspace. It reads data and changes nothing.
 */
export const EXECUTE_QUERIES_PATH = /^(?:\/groups\/[^/]+)?\/datasets\/[^/]+\/executeQueries$/;

/** The only Fabric POST a read-only tool may send: reading a semantic model's definition. It changes nothing. */
export const GET_DEFINITION_PATH = /^\/workspaces\/[^/]+\/semanticModels\/[^/]+\/getDefinition$/;

/**
 * Fabric error codes the client keeps from an error answer (`errorCode`), so a tool can say what went wrong in its own
 * words. Any other code, and the vendor's message, is never read into an error.
 */
export const KNOWN_FABRIC_ERROR_CODES: ReadonlySet<string> = new Set([
  'OperationNotSupportedForItem',
  'CorruptedPayload',
  'InvalidDefinitionParts',
  'InvalidDefinitionFormat',
  'ItemNotFound',
  'InsufficientPrivileges',
  'InsufficientScopes',
  'Unauthorized',
  'FeatureNotAvailable',
  'CapacityNotActive',
  'InvalidInput',
  'RequestBlocked',
  'ItemDefinitionBlockedBySensitivityLabel',
]);

/** Most time spent waiting for one long-running Fabric operation (default 120 s). */
const DEFAULT_OPERATION_BUDGET_MS = 120_000;

export const DEFAULT_MAX_RESPONSE_BYTES = 10 * 1024 * 1024;
const MAX_RESPONSE_BYTES_LIMIT = 100 * 1024 * 1024;

const RETRYABLE_STATUS = new Set([429, 502, 503, 504]);
/** Largest delay accepted by Node timers. */
const MAX_TIMER_MS = 2_147_483_647;
/** Error codes (on `error.cause`) of connection-level failures worth retrying. */
/** System error codes a network error may name: a fixed list, so no other text from a cause is ever shown. */
const SHOWN_NETWORK_CODES: ReadonlySet<string> = new Set([
  'ECONNRESET',
  'ECONNREFUSED',
  'ECONNABORTED',
  'ETIMEDOUT',
  'EPIPE',
  'EAI_AGAIN',
  'ENOTFOUND',
  'EHOSTUNREACH',
  'ENETUNREACH',
  'UND_ERR_CONNECT_TIMEOUT',
  'UND_ERR_HEADERS_TIMEOUT',
  'UND_ERR_BODY_TIMEOUT',
  'UND_ERR_SOCKET',
  'CERT_HAS_EXPIRED',
  'DEPTH_ZERO_SELF_SIGNED_CERT',
  'SELF_SIGNED_CERT_IN_CHAIN',
  'UNABLE_TO_VERIFY_LEAF_SIGNATURE',
  'ERR_TLS_CERT_ALTNAME_INVALID',
]);

const TRANSIENT_NETWORK_CODES = new Set([
  'ECONNRESET',
  'ECONNREFUSED',
  'ECONNABORTED',
  'ETIMEDOUT',
  'EPIPE',
  'EAI_AGAIN',
  'ENETUNREACH',
  'EHOSTUNREACH',
  'UND_ERR_SOCKET',
  'UND_ERR_CLOSED',
  'UND_ERR_CONNECT_TIMEOUT',
  'UND_ERR_HEADERS_TIMEOUT',
  'UND_ERR_BODY_TIMEOUT',
]);

/**
 * The client as handed to tool handlers. Read-only tools get a view whose
 * non-GET methods throw (see readOnlyClient), so the write gate does not
 * depend on tool annotations alone.
 */
export interface UpstreamClient {
  get<T>(path: string, query?: Record<string, QueryValue>): Promise<T>;
  post<T>(path: string, body?: unknown, query?: Record<string, QueryValue>): Promise<T>;
  patch<T>(path: string, body?: unknown): Promise<T>;
  /** A DAX query (POST .../executeQueries). Read-only: allowed for read tools too. */
  executeQueries<T>(path: string, body: unknown): Promise<T>;
  /** A POST whose answer is 202 Accepted with the request's id in a header (a dataset refresh). */
  postAccepted(path: string, body: unknown): Promise<{ requestId: string | null }>;
  /**
   * A POST to the Fabric REST API that may run as a long-running operation (200 with the answer, or 202 and then
   * polled until it succeeds or fails). `wantResult` fetches the operation's result when it ran long. Throws
   * FabricOperationError when the operation failed, and FabricOperationPendingError when it did not end in time (it
   * may still be carried out).
   */
  fabricOperation<T>(path: string, body: unknown, options?: { query?: Record<string, QueryValue>; wantResult?: boolean }): Promise<T | null>;
}

/** A long-running Fabric operation that ended as failed. `code` is one of KNOWN_FABRIC_ERROR_CODES, or undefined. */
export class FabricOperationError extends Error {
  readonly code: string | undefined;
  constructor(code: string | undefined) {
    super(`The Power BI operation failed${code ? ` (${code})` : ''}.`);
    this.name = 'FabricOperationError';
    this.code = code;
  }
}

/** A long-running Fabric operation that had not ended when the client stopped waiting: it may still be carried out. */
export class FabricOperationPendingError extends Error {
  constructor(seconds: number) {
    super(`The Power BI operation had not finished after ${seconds} seconds; it may still be carried out.`);
    this.name = 'FabricOperationPendingError';
  }
}

/**
 * Power BI accepted a long-running operation, but asking how it went failed (an expired token, a lost connection, an
 * error answer): it may have been carried out. A kind of FabricOperationPendingError, so a caller that treats an
 * unfinished operation as unknown treats this one the same.
 */
export class FabricOperationUnconfirmedError extends FabricOperationPendingError {
  constructor() {
    super(0);
    this.message = 'Power BI accepted the operation, but how it ended could not be read; it may have been carried out.';
    this.name = 'FabricOperationUnconfirmedError';
  }
}

/**
 * A view of the client that only allows GET. A read-only tool that needs a
 * POST (e.g. a search endpoint that takes a body) should get an explicit,
 * named method here rather than the full client.
 */
export function readOnlyClient(client: UpstreamClient, toolName: string): UpstreamClient {
  const refuse = (method: string) => async () => {
    throw new Error(`Read-only tool ${toolName} attempted an upstream ${method}; refused.`);
  };
  return {
    get: (path, query) => client.get(path, query),
    post: refuse('POST'),
    patch: refuse('PATCH'),
    executeQueries: async (path, body) => {
      if (!EXECUTE_QUERIES_PATH.test(path)) {
        throw new Error(`Read-only tool ${toolName} attempted an upstream POST that is not a DAX query; refused.`);
      }
      return client.executeQueries(path, body);
    },
    postAccepted: refuse('POST'),
    fabricOperation: async (path, body, options) => {
      if (!GET_DEFINITION_PATH.test(path)) {
        throw new Error(`Read-only tool ${toolName} attempted a Fabric POST that does not read a model definition; refused.`);
      }
      return client.fabricOperation(path, body, options);
    },
  };
}

/**
 * Client for the upstream API. Authenticates with one person's Entra access token (Bearer).
 *
 * Redirects are never followed, so the key cannot be forwarded to another
 * origin. Idempotent GETs are retried with backoff on throttling, gateway
 * errors and transient network failures; other methods are never retried.
 * A missing access token only fails when a request is made, so the
 * tool list can be read without credentials.
 *
 * Each client owns a SecretRedactor holding its own key and key header;
 * errors raised by the client, and the audit and tool results of calls
 * made through it, are redacted with it.
 */
export class PowerbiClient implements UpstreamClient {
  readonly redactor: SecretRedactor;
  private readonly accessToken?: string;
  readonly baseUrl: string;
  readonly fabricBaseUrl: string;
  private readonly operationBudgetMs: number;
  private readonly fetchImpl: typeof fetch;
  private readonly timeoutMs: number;
  private readonly maxResponseBytes: number;
  private readonly maxAttempts: number;
  private readonly retryBaseDelayMs: number;
  private readonly retryBudgetMs: number;
  private readonly semaphore: Semaphore;
  private readonly sleep: (ms: number) => Promise<void>;

  constructor(options: PowerbiClientOptions = {}) {
    const credentialEnv = options.credentialEnv ?? process.env;
    this.accessToken = options.accessToken ?? readEnvString('POWERBI_ACCESS_TOKEN', credentialEnv);
    this.redactor = new SecretRedactor().addHeader(API_KEY_HEADER).addSecret(this.accessToken);
    const baseUrl = options.baseUrl ?? readEnvString('POWERBI_BASE_URL', credentialEnv) ?? DEFAULT_BASE_URL;
    this.baseUrl = trimTrailingSlash(baseUrl);
    const allowCustom = options.allowCustomBaseUrl ?? readEnvBoolean('POWERBI_ALLOW_CUSTOM_BASE_URL', false);
    assertSafeBaseUrl(this.baseUrl, allowCustom);
    this.fabricBaseUrl = trimTrailingSlash(
      options.fabricBaseUrl ?? readEnvString('POWERBI_FABRIC_BASE_URL', credentialEnv) ?? DEFAULT_FABRIC_BASE_URL,
    );
    assertSafeBaseUrl(this.fabricBaseUrl, allowCustom);
    this.operationBudgetMs = intOption('operationBudgetMs', options.operationBudgetMs, undefined, DEFAULT_OPERATION_BUDGET_MS, 0, 600_000);
    this.fetchImpl = options.fetchImpl ?? fetch;
    this.timeoutMs = intOption('timeoutMs', options.timeoutMs, 'POWERBI_TIMEOUT_MS', 30_000, 1, MAX_TIMER_MS);
    this.maxResponseBytes = intOption(
      'maxResponseBytes',
      options.maxResponseBytes,
      'POWERBI_MAX_RESPONSE_BYTES',
      DEFAULT_MAX_RESPONSE_BYTES,
      1,
      MAX_RESPONSE_BYTES_LIMIT,
    );
    this.semaphore = new Semaphore(
      intOption('maxConcurrency', options.maxConcurrency, 'POWERBI_MAX_CONCURRENCY', 4, 1, 64),
    );
    this.maxAttempts = intOption('maxAttempts', options.maxAttempts, undefined, 3, 1, 10);
    this.retryBaseDelayMs = intOption('retryBaseDelayMs', options.retryBaseDelayMs, undefined, 500, 0, 60_000);
    this.retryBudgetMs = intOption('retryBudgetMs', options.retryBudgetMs, undefined, 10_000, 0, 600_000);
    this.sleep = options.sleep ?? (ms => new Promise(resolve => setTimeout(resolve, ms)));
  }

  async get<T>(path: string, query?: Record<string, QueryValue>): Promise<T> {
    return this.request<T>('GET', this.buildUrl(path, query));
  }

  async post<T>(path: string, body?: unknown, query?: Record<string, QueryValue>): Promise<T> {
    return this.request<T>('POST', this.buildUrl(path, query), body);
  }

  async patch<T>(path: string, body?: unknown): Promise<T> {
    return this.request<T>('PATCH', this.buildUrl(path), body);
  }

  async executeQueries<T>(path: string, body: unknown): Promise<T> {
    if (!EXECUTE_QUERIES_PATH.test(path)) {
      throw new Error('Refused: not a DAX query path.');
    }
    return this.request<T>('POST', this.buildUrl(path), body, undefined, 'dax');
  }

  async postAccepted(path: string, body: unknown): Promise<{ requestId: string | null }> {
    let requestId: string | null = null;
    await this.request<unknown>('POST', this.buildUrl(path), body, headers => {
      requestId = acceptedRequestId(headers);
    });
    return { requestId };
  }

  buildUrl(path: string, query?: Record<string, QueryValue>): string {
    const normalizedPath = path.startsWith('/') ? path : `/${path}`;
    const url = new URL(`${this.baseUrl}${normalizedPath}`);

    for (const [key, value] of Object.entries(query ?? {})) {
      if (value === undefined || value === null || value === '') {
        continue;
      }
      url.searchParams.set(key, String(value));
    }

    return url.toString();
  }

  private headers(): Record<string, string> {
    if (!this.accessToken) {
      throw new Error('Missing POWERBI_ACCESS_TOKEN. Set it in the MCP server environment.');
    }
    return {
      Accept: 'application/json',
      'User-Agent': USER_AGENT,
      [API_KEY_HEADER]: `Bearer ${this.accessToken}`,
    };
  }

  private async request<T>(
    method: HttpMethod,
    url: string,
    body?: unknown,
    onHeaders?: (headers: Headers, status: number) => void,
    readError: boolean | 'dax' = false,
  ): Promise<T> {
    const headers = this.headers();
    const init: RequestInit = { method, headers };
    if (body !== undefined) {
      headers['Content-Type'] = 'application/json';
      init.body = JSON.stringify(body);
    }

    return this.execute(method, url, init, async response => {
      if (isRedirect(response.status)) {
        await discardBody(response);
        throw new UpstreamRedirectError(this.redactor.redact(redirectRefusedMessage(response, method, url)), {
          status: response.status,
          requestId: requestIdFrom(response.headers),
        });
      }

      if (!response.ok) {
        // The body is the vendor's text: it is never read into an error, a result or an audit record. From a Fabric
        // answer only its errorCode is kept, and only when it is one of KNOWN_FABRIC_ERROR_CODES.
        // From a DAX query's error only the kind of error is kept (classifyDaxError), never its text.
        let code: string | undefined;
        let daxError: DaxErrorClass | undefined;
        if (readError === 'dax') daxError = await daxErrorOf(response);
        else if (readError) code = await knownErrorCode(response);
        else await discardBody(response);
        throw new PowerbiHttpError({
          status: response.status,
          url: describeUrl(url),
          retryAfter: response.headers.get('retry-after') ?? undefined,
          requestId: requestIdFrom(response.headers),
          ...(code ? { code } : {}),
          ...(daxError ? { daxError } : {}),
        });
      }

      onHeaders?.(response.headers, response.status);
      return (await readResponseBody(response, this.maxResponseBytes)) as T;
    });
  }

  async fabricOperation<T>(
    path: string,
    body: unknown,
    options: { query?: Record<string, QueryValue>; wantResult?: boolean } = {},
  ): Promise<T | null> {
    const url = this.fabricUrl(path, options.query);
    let accepted = false;
    let operationId: string | null = null;
    let retryAfterMs: number | undefined;
    const answer = await this.request<T>('POST', url, body, (headers, status) => {
      if (status !== 202) return;
      accepted = true;
      operationId = operationIdFrom(headers);
      retryAfterMs = parseRetryAfterMs(headers.get('retry-after'));
    }, true);
    if (!accepted) return answer ?? null;
    if (operationId === null) {
      // Accepted, but without an id we can follow: whether it was carried out cannot be told.
      throw new FabricOperationPendingError(0);
    }
    return this.waitForOperation<T>(operationId, retryAfterMs, options.wantResult === true);
  }

  /** Polls a long-running Fabric operation by its id (a GUID) until it ends or the budget is spent. */
  private async waitForOperation<T>(operationId: string, firstWaitMs: number | undefined, wantResult: boolean): Promise<T | null> {
    const stateUrl = this.fabricUrl(`/operations/${operationId}`);
    let waited = 0;
    let wait = clampWait(firstWaitMs ?? 2_000);
    for (;;) {
      if (waited + wait > this.operationBudgetMs) {
        throw new FabricOperationPendingError(Math.round(this.operationBudgetMs / 1000));
      }
      await this.sleep(wait);
      waited += wait;
      let state: Record<string, unknown> | null;
      try {
        state = (await this.request<unknown>('GET', stateUrl, undefined, undefined, true)) as Record<string, unknown> | null;
      } catch {
        // The operation was accepted: a failed poll says nothing about whether it was carried out.
        throw new FabricOperationUnconfirmedError();
      }
      const status = typeof state?.status === 'string' ? state.status : '';
      if (status === 'Succeeded') {
        return wantResult ? ((await this.request<T>('GET', `${stateUrl}/result`, undefined, undefined, true)) ?? null) : null;
      }
      if (status === 'Failed') {
        const error = state?.error && typeof state.error === 'object' ? (state.error as Record<string, unknown>) : {};
        const code = typeof error.errorCode === 'string' && KNOWN_FABRIC_ERROR_CODES.has(error.errorCode) ? error.errorCode : undefined;
        throw new FabricOperationError(code);
      }
      wait = clampWait(wait * 1.5);
    }
  }

  private fabricUrl(path: string, query?: Record<string, QueryValue>): string {
    const url = new URL(`${this.fabricBaseUrl}${path.startsWith('/') ? path : `/${path}`}`);
    for (const [key, value] of Object.entries(query ?? {})) {
      if (value === undefined || value === null || value === '') continue;
      url.searchParams.set(key, String(value));
    }
    return url.toString();
  }

  /**
   * Run one logical request: limit concurrency, apply the timeout, and retry
   * idempotent GETs on retryable statuses and transient network errors
   * within the retry budget. `handle` runs while the concurrency slot is
   * held, so body reads count against it.
   */
  private async execute<R>(
    method: HttpMethod,
    url: string,
    init: RequestInit,
    handle: (response: Response) => Promise<R>,
  ): Promise<R> {
    const maxAttempts = method === 'GET' ? this.maxAttempts : 1;
    let slept = 0;

    for (let attempt = 1; ; attempt += 1) {
      const canRetry = attempt < maxAttempts;
      let delayMs: number | undefined;
      const release = await this.semaphore.acquire();
      try {
        const signal = AbortSignal.timeout(this.timeoutMs);
        let response: Response | undefined;
        try {
          response = await this.fetchImpl(url, { ...init, redirect: 'manual', signal });
        } catch (error) {
          delayMs = canRetry && isTransientNetworkError(error) ? this.retryDelay(attempt, undefined, slept) : undefined;
          if (delayMs === undefined) {
            throw this.transportError(method, url, error);
          }
        }

        if (response) {
          if (canRetry && RETRYABLE_STATUS.has(response.status)) {
            delayMs = this.retryDelay(attempt, parseRetryAfterMs(response.headers.get('retry-after')), slept);
          }
          if (delayMs === undefined) {
            try {
              return await handle(response);
            } catch (error) {
              // Failures while reading the body surface as raw fetch errors.
              if (isTimeoutError(error)) {
                throw this.transportError(method, url, error);
              }
              if (!isTransientNetworkError(error)) {
                throw error;
              }
              delayMs = canRetry ? this.retryDelay(attempt, undefined, slept) : undefined;
              if (delayMs === undefined) {
                throw this.transportError(method, url, error);
              }
            }
          }
          await discardBody(response);
        }
      } finally {
        release();
      }
      // Wait outside the concurrency slot.
      const wait = delayMs ?? 0;
      slept += wait;
      await this.sleep(wait);
    }
  }

  /**
   * Delay before the next attempt: exponential backoff with jitter, or the
   * server's Retry-After if longer. Undefined when the wait would exceed the
   * remaining retry budget (the caller then gives up).
   */
  private retryDelay(attempt: number, retryAfterMs: number | undefined, slept: number): number | undefined {
    const backoff = this.retryBaseDelayMs * 2 ** (attempt - 1) + Math.random() * this.retryBaseDelayMs;
    const delay = Math.max(backoff, retryAfterMs ?? 0);
    return slept + delay > this.retryBudgetMs ? undefined : delay;
  }

  // Our own words with the method only: the address is configuration and is not quoted.
  private transportError(method: HttpMethod, _url: string, error: unknown): Error {
    if (isTimeoutError(error)) {
      return new Error(this.redactor.redact(`Power BI API request timed out after ${this.timeoutMs} ms (${method}).`));
    }
    // Only a system error code (ECONNREFUSED, ENOTFOUND, ...) from the cause, never its message.
    const code = (error instanceof Error ? (error.cause as { code?: unknown } | undefined)?.code : undefined) ?? undefined;
    const shown = typeof code === 'string' && SHOWN_NETWORK_CODES.has(code) ? ` (${code})` : '';
    return new Error(this.redactor.redact(`Network error calling the Power BI API (${method})${shown}.`), { cause: error });
  }
}

/** Option value if given (validated), else the environment variable (if any), else the default. */
function intOption(
  optionName: string,
  value: number | undefined,
  envName: string | undefined,
  fallback: number,
  min: number,
  max: number,
): number {
  if (value !== undefined) {
    if (!Number.isSafeInteger(value) || value < min || value > max) {
      // The value is not quoted: an option may hold a secret put there by mistake.
      throw new ConfigError(`${optionName} must be an integer between ${min} and ${max}.`);
    }
    return value;
  }
  return envName ? readEnvInteger(envName, fallback, { min, max }) : fallback;
}

class Semaphore {
  private active = 0;
  private readonly waiters: Array<() => void> = [];

  constructor(private readonly limit: number) {}

  async acquire(): Promise<() => void> {
    if (this.active >= this.limit) {
      await new Promise<void>(resolve => this.waiters.push(resolve));
    } else {
      this.active += 1;
    }
    let released = false;
    return () => {
      if (released) {
        return;
      }
      released = true;
      const next = this.waiters.shift();
      if (next) {
        next(); // hand the slot over directly
      } else {
        this.active -= 1;
      }
    };
  }
}

function isRedirect(status: number): boolean {
  return status >= 300 && status < 400;
}

/** The redirect's Location is the vendor's text and is never quoted; only the status and our own request. */
function redirectRefusedMessage(response: Response, method: HttpMethod, _url: string): string {
  return (
    `Power BI API responded with a redirect (HTTP ${response.status}) for ${method}; ` +
    'redirects are not followed. Check POWERBI_BASE_URL.'
  );
}

function isTimeoutError(error: unknown): boolean {
  return error instanceof Error && (error.name === 'TimeoutError' || error.name === 'AbortError');
}

/** fetch reports connection failures as TypeError with a coded cause; only those are retried. */
function isTransientNetworkError(error: unknown): boolean {
  if (!(error instanceof TypeError)) {
    return false;
  }
  return causeCodes(error.cause).some(code => TRANSIENT_NETWORK_CODES.has(code));
}

function causeCodes(cause: unknown, depth = 0): string[] {
  if (typeof cause !== 'object' || cause === null || depth > 3) {
    return [];
  }
  const codes: string[] = [];
  const { code, errors, cause: inner } = cause as { code?: unknown; errors?: unknown; cause?: unknown };
  if (typeof code === 'string') {
    codes.push(code);
  }
  if (Array.isArray(errors)) {
    for (const entry of errors) {
      codes.push(...causeCodes(entry, depth + 1));
    }
  }
  codes.push(...causeCodes(inner, depth + 1));
  return codes;
}

/** Read at most `limit` bytes of the body; cancels the rest and reports whether it was longer. */
async function readUpTo(response: Response, limit: number): Promise<{ bytes: Uint8Array; exceeded: boolean }> {
  if (!response.body) {
    return { bytes: new Uint8Array(0), exceeded: false };
  }
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  let exceeded = false;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) {
      break;
    }
    if (total + value.byteLength > limit) {
      chunks.push(value.subarray(0, limit - total));
      total = limit;
      exceeded = true;
      await reader.cancel().catch(() => undefined);
      break;
    }
    chunks.push(value);
    total += value.byteLength;
  }
  const bytes = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return { bytes, exceeded };
}

async function discardBody(response: Response): Promise<void> {
  try {
    await response.body?.cancel();
  } catch {
    // ignore
  }
}

/** Successful bodies are read up to maxBytes; a larger response is an error, not a truncated result. */
async function readResponseBody(response: Response, maxBytes: number): Promise<unknown> {
  const declared = Number(response.headers.get('content-length') ?? 0);
  if (Number.isFinite(declared) && declared > maxBytes) {
    await discardBody(response);
    throw new Error(`Power BI API response of ${declared} bytes exceeds the ${maxBytes} byte limit (POWERBI_MAX_RESPONSE_BYTES).`);
  }
  let read: { bytes: Uint8Array; exceeded: boolean };
  try {
    read = await readUpTo(response, maxBytes);
  } catch (error) {
    // A timeout or a dropped connection goes on to execute(), which reports it as a transport error. Anything else
    // thrown while reading the body is replaced by a fixed text: its message is not ours.
    if (isTimeoutError(error) || isTransientNetworkError(error)) {
      throw error;
    }
    throw new Error('The Power BI API response could not be read.');
  }
  const { bytes, exceeded } = read;
  if (exceeded) {
    throw new Error(`Power BI API response exceeds the ${maxBytes} byte limit (POWERBI_MAX_RESPONSE_BYTES).`);
  }
  const text = new TextDecoder().decode(bytes);
  if (!text) {
    return null;
  }
  const contentType = response.headers.get('content-type') ?? '';
  if (!contentType.includes('application/json')) {
    return text;
  }
  try {
    return JSON.parse(text) as unknown;
  } catch {
    return text;
  }
}

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/**
 * The id Power BI gives a refresh it accepted: the `RequestId` header (a GUID), or the last segment of `Location` when
 * that is a GUID. Only a GUID is kept, never any other header text.
 */
function acceptedRequestId(headers: Headers): string | null {
  const direct = headers.get('requestid')?.trim();
  if (direct && GUID.test(direct)) return direct.toLowerCase();
  const last = headers.get('location')?.split('?')[0]?.split('/').pop()?.trim();
  return last && GUID.test(last) ? last.toLowerCase() : null;
}

/** The id of an accepted long-running Fabric operation: `x-ms-operation-id`, or the last segment of `Location`. */
function operationIdFrom(headers: Headers): string | null {
  const direct = headers.get('x-ms-operation-id')?.trim();
  if (direct && GUID.test(direct)) return direct.toLowerCase();
  const last = headers.get('location')?.split('?')[0]?.split('/').filter(Boolean).pop()?.trim();
  return last && GUID.test(last) ? last.toLowerCase() : null;
}

/** A wait between polls: at least 1 s, at most 10 s. */
function clampWait(ms: number): number {
  return Math.min(10_000, Math.max(1_000, Math.round(ms)));
}

/** The kind of a DAX query's error (classifyDaxError); nothing else of the answer is kept. At most 64 KB is read. */
async function daxErrorOf(response: Response): Promise<DaxErrorClass> {
  try {
    const { bytes, exceeded } = await readUpTo(response, 64 * 1024);
    if (exceeded) return classifyDaxError(undefined, response.status);
    let parsed: unknown;
    try {
      parsed = JSON.parse(new TextDecoder().decode(bytes)) as unknown;
    } catch {
      parsed = new TextDecoder().decode(bytes);
    }
    return classifyDaxError(parsed, response.status);
  } catch {
    return classifyDaxError(undefined, response.status);
  }
}

/**
 * The `errorCode` of a Fabric error answer when it is one of KNOWN_FABRIC_ERROR_CODES; nothing else of the answer is
 * kept. At most 64 KB of the body is read.
 */
async function knownErrorCode(response: Response): Promise<string | undefined> {
  try {
    const { bytes, exceeded } = await readUpTo(response, 64 * 1024);
    if (exceeded) return undefined;
    const parsed = JSON.parse(new TextDecoder().decode(bytes)) as unknown;
    const code = parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>).errorCode : undefined;
    return typeof code === 'string' && KNOWN_FABRIC_ERROR_CODES.has(code) ? code : undefined;
  } catch {
    return undefined;
  }
}

function trimTrailingSlash(value: string): string {
  let end = value.length;
  while (end > 0 && value[end - 1] === '/') {
    end -= 1;
  }
  return value.slice(0, end);
}

function assertSafeBaseUrl(baseUrl: string, allowCustomHost: boolean): void {
  let parsed: URL;
  try {
    parsed = new URL(baseUrl);
  } catch {
    throw new ConfigError('POWERBI_BASE_URL is not a valid URL.');
  }

  if (parsed.username || parsed.password || baseUrl.includes('?') || baseUrl.includes('#')) {
    throw new ConfigError('POWERBI_BASE_URL must not contain credentials, a query string or a fragment.');
  }

  if (isLocalHost(parsed.hostname) && (parsed.protocol === 'http:' || parsed.protocol === 'https:')) {
    return;
  }

  if (parsed.protocol !== 'https:') {
    throw new ConfigError(
      // The scheme is not quoted: it is part of a configuration value.
      'Refusing to send the access token over a scheme other than https://. Use https:// (loopback http:// is allowed for local mocks).',
    );
  }

  const host = parsed.hostname.toLowerCase();
  if (
    UPSTREAM_HOST_SUFFIXES.length === 0 ||
    allowCustomHost ||
    UPSTREAM_HOST_SUFFIXES.some(suffix => host === suffix || host.endsWith(`.${suffix}`))
  ) {
    return;
  }

  // The host is not quoted: it is a configuration value.
  throw new ConfigError(
    `Refusing to send the access token to that host: POWERBI_BASE_URL must be on ${UPSTREAM_HOST_SUFFIXES.join(', ')}. ` +
      'Set POWERBI_ALLOW_CUSTOM_BASE_URL=true to allow another host.',
  );
}

function isLocalHost(hostname: string): boolean {
  return hostname === 'localhost' || hostname === '127.0.0.1' || hostname === '::1' || hostname === '[::1]';
}
