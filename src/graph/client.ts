import { type Env, readEnvInteger } from '../config-env.js';
import { GraphHttpError, requestIdFrom } from '../errors.js';
import { pathSegment } from './path.js';

export const GRAPH_DEFAULT_BASE_URL = 'https://graph.microsoft.com/v1.0';
export const GRAPH_DEFAULT_AUTHORITY_HOST = 'https://login.microsoftonline.com';
export const GRAPH_DEFAULT_SCOPE = 'https://graph.microsoft.com/.default';
export const GRAPH_DEFAULT_TIMEOUT_MS = 30_000;
/** Error bodies are read up to this many bytes. */
const MAX_ERROR_BODY_BYTES = 64 * 1024;

/** MS_TIMEOUT_MS, validated (1 ms to 10 minutes); throws ConfigError on invalid values. */
export function graphEnvTimeoutMs(env: Env = process.env): number {
  return readEnvInteger('MS_TIMEOUT_MS', GRAPH_DEFAULT_TIMEOUT_MS, { min: 1, max: 600_000 }, env);
}

export type GraphHttpMethod = 'GET' | 'POST' | 'PUT' | 'PATCH' | 'DELETE';
export type GraphQueryValue = string | number | boolean | null | undefined | Array<string | number | boolean>;

export interface GraphClientOptions {
  tenantId?: string;
  clientId?: string;
  clientSecret?: string;
  /** Pre-fetched bearer token; short-circuits all grants. */
  accessToken?: string;
  /**
   * Delegated OAuth refresh token. When set (and no static accessToken), the
   * client mints short-lived DELEGATED access tokens via the refresh_token grant
   * instead of client_credentials — so calls act on-behalf-of the user who
   * consented, bounded by that user's own roles.
   */
  refreshToken?: string;
  baseUrl?: string;
  authorityHost?: string;
  scope?: string;
  fetchImpl?: typeof fetch;
  timeoutMs?: number;
}

export interface GraphRequest {
  method: GraphHttpMethod;
  path: string;
  query?: Record<string, GraphQueryValue>;
  body?: unknown;
  headers?: Record<string, string>;
}

export interface GraphResponse<T = unknown> {
  data: T;
  nextLink?: string;
  status: number;
}

interface OAuthToken {
  access_token?: string;
  token_type?: string;
  expires_in?: number;
  ext_expires_in?: number;
  refresh_token?: string;
}

export class GraphClient {
  readonly baseUrl: string;
  private readonly tenantId?: string;
  private readonly clientId?: string;
  private readonly clientSecret?: string;
  private readonly staticAccessToken?: string;
  private readonly refreshToken?: string;
  private readonly authorityHost: string;
  private readonly scope: string;
  private readonly fetchImpl: typeof fetch;
  private readonly timeoutMs: number;
  private cachedToken?: { accessToken: string; expiresAt: number };
  /** Most recent (possibly rotated) delegated refresh token; callers persist this. */
  latestRefreshToken?: string;

  constructor(options: GraphClientOptions = {}) {
    this.tenantId = options.tenantId ?? process.env.MS_TENANT_ID;
    this.clientId = options.clientId ?? process.env.MS_CLIENT_ID;
    this.clientSecret = options.clientSecret ?? process.env.MS_CLIENT_SECRET;
    this.staticAccessToken = options.accessToken ?? process.env.MS_ACCESS_TOKEN;
    this.refreshToken = options.refreshToken ?? process.env.MS_REFRESH_TOKEN;
    this.latestRefreshToken = this.refreshToken;
    this.baseUrl = trimTrailingSlash(options.baseUrl ?? process.env.MS_GRAPH_BASE_URL ?? GRAPH_DEFAULT_BASE_URL);
    assertSafeBaseUrl(this.baseUrl);
    this.authorityHost = trimTrailingSlash(
      options.authorityHost ?? process.env.MS_AUTHORITY_HOST ?? GRAPH_DEFAULT_AUTHORITY_HOST,
    );
    this.scope = options.scope ?? process.env.MS_GRAPH_SCOPE ?? GRAPH_DEFAULT_SCOPE;
    this.fetchImpl = options.fetchImpl ?? fetch;
    this.timeoutMs = options.timeoutMs ?? graphEnvTimeoutMs();
  }

  async get<T = unknown>(path: string, query?: Record<string, GraphQueryValue>): Promise<GraphResponse<T>> {
    return this.request<T>({ method: 'GET', path, query });
  }

  async post<T = unknown>(
    path: string,
    body?: unknown,
    query?: Record<string, GraphQueryValue>,
  ): Promise<GraphResponse<T>> {
    return this.request<T>({ method: 'POST', path, query, body });
  }

  async patch<T = unknown>(
    path: string,
    body?: unknown,
    query?: Record<string, GraphQueryValue>,
  ): Promise<GraphResponse<T>> {
    return this.request<T>({ method: 'PATCH', path, query, body });
  }

  async delete<T = unknown>(
    path: string,
    body?: unknown,
    query?: Record<string, GraphQueryValue>,
  ): Promise<GraphResponse<T>> {
    return this.request<T>({ method: 'DELETE', path, query, body });
  }

  /**
   * A write against an object that was just created can still get
   * `404 Request_ResourceNotFound`: Entra replicates asynchronously, and a read
   * succeeding on one replica says nothing about the one the next call lands on.
   * Observed: create_user returned, a GET confirmed the account, and the
   * PATCH a second later still could not see it.
   *
   * So a WRITE that reports the resource missing is retried briefly. Reads and
   * deletes are left alone: a 404 there is an answer callers depend on
   * (removeManager reads it as "no manager set"), and retrying it would make
   * every such path slow for nothing.
   */
  private shouldRetryMissing(request: GraphRequest, error: unknown): boolean {
    if (!(error instanceof GraphHttpError) || error.status !== 404) return false;
    if (request.method !== 'PATCH' && request.method !== 'PUT' && request.method !== 'POST') return false;
    return /Request_ResourceNotFound/i.test(error.message);
  }

  async request<T = unknown>(request: GraphRequest): Promise<GraphResponse<T>> {
    const attempts = 6;
    for (let attempt = 1; ; attempt += 1) {
      try {
        return await this.requestOnce<T>(request);
      } catch (error) {
        if (attempt >= attempts || !this.shouldRetryMissing(request, error)) throw error;
        await new Promise(resolve => setTimeout(resolve, 2_000));
      }
    }
  }

  private async requestOnce<T = unknown>(request: GraphRequest): Promise<GraphResponse<T>> {
    const url = this.url(request.path, request.query);
    const headers: Record<string, string> = {
      Accept: 'application/json',
      Authorization: `Bearer ${await this.accessToken()}`,
      ...request.headers,
    };

    if (request.body !== undefined) {
      headers['Content-Type'] = 'application/json';
    }

    const response = await this.fetchImpl(url, {
      method: request.method,
      headers,
      body: request.body === undefined ? undefined : JSON.stringify(request.body),
      // Never follow redirects: they would carry the bearer token or client secret elsewhere.
      redirect: 'manual',
      signal: AbortSignal.timeout(this.timeoutMs),
    });

    assertNotRedirect(response, request.method, url);
    const responseBody = response.ok ? await readResponseBody(response) : await readErrorBodyOrNothing(response);

    if (!response.ok) {
      throw new GraphHttpError({
        status: response.status,
        method: request.method,
        url,
        payload: responseBody,
        retryAfter: response.headers.get('retry-after') ?? undefined,
        // An id in the form of one first (REQUEST_ID_HEADERS), else the header's value as before, for the message.
        requestId:
          requestIdFrom(response.headers) ??
          response.headers.get('request-id') ??
          response.headers.get('x-ms-request-id') ??
          response.headers.get('client-request-id') ??
          undefined,
        fallbackMessage: typeof responseBody === 'string' ? responseBody : undefined,
      });
    }

    return {
      data: responseBody as T,
      nextLink: extractNextLink(responseBody),
      status: response.status,
    };
  }

  /**
   * PUT raw bytes (a file's content). With `failOnConflict`, an existing item of the same name is not replaced
   * (`@microsoft.graph.conflictBehavior=fail`). Never retried: an upload is sent once.
   */
  async upload<T = unknown>(path: string, bytes: Uint8Array, contentType: string, failOnConflict = false): Promise<GraphResponse<T>> {
    const url = this.url(failOnConflict ? `${path}?@microsoft.graph.conflictBehavior=fail` : path);
    const response = await this.fetchImpl(url, {
      method: 'PUT',
      headers: { Accept: 'application/json', Authorization: `Bearer ${await this.accessToken()}`, 'Content-Type': contentType },
      body: bytes,
      redirect: 'manual',
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    assertNotRedirect(response, 'PUT', url);
    const responseBody = response.ok ? await readResponseBody(response) : await readErrorBodyOrNothing(response);
    if (!response.ok) {
      throw new GraphHttpError({
        status: response.status,
        method: 'PUT',
        url,
        payload: responseBody,
        requestId: requestIdFrom(response.headers),
        fallbackMessage: typeof responseBody === 'string' ? responseBody : undefined,
      });
    }
    return { data: responseBody as T, status: response.status };
  }

  /**
   * The address a Graph GET redirects to (a file's content: a short-lived, pre-authenticated download address). The
   * redirect is read, never followed with the token.
   */
  async redirectLocation(path: string): Promise<string> {
    const url = this.url(path);
    const response = await this.fetchImpl(url, {
      method: 'GET',
      headers: { Authorization: `Bearer ${await this.accessToken()}` },
      redirect: 'manual',
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    void response.body?.cancel().catch(() => undefined);
    const location = response.headers.get('location');
    if (response.status >= 300 && response.status < 400 && location) return location;
    throw new GraphHttpError({
      status: response.ok ? 502 : response.status,
      method: 'GET',
      url,
      requestId: requestIdFrom(response.headers),
      fallbackMessage: 'Microsoft Graph did not give a download address.',
    });
  }

  /**
   * Fetches a pre-authenticated download address from SharePoint or OneDrive (https, a host under sharepoint.com),
   * WITHOUT the access token, up to `maxBytes`. Any other address is refused before a request is made.
   */
  async downloadPreauthenticated(location: string, maxBytes: number): Promise<Buffer> {
    const parsed = preauthenticatedUrl(location, isSharePointHost);
    const response = await this.fetchImpl(parsed.toString(), {
      method: 'GET',
      redirect: 'manual',
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    if (!response.ok) {
      void response.body?.cancel().catch(() => undefined);
      throw new GraphHttpError({ status: response.status, method: 'GET', url: `${parsed.origin}/`, requestId: requestIdFrom(response.headers) });
    }
    // The bytes as they are: a spreadsheet is not text, and a text file is decoded by its caller.
    const { bytes, exceeded } = await readBytesUpTo(response, maxBytes);
    if (exceeded) throw new DownloadTooLargeError();
    return bytes;
  }

  /**
   * Opens a Graph GET that answers with a file's bytes (a mail attachment's `$value`) as a stream. The timeout covers
   * the answer's headers only, so a large file can stream for as long as it takes. Nothing is read or kept here.
   */
  async openStream(path: string): Promise<OpenedStream> {
    const url = this.url(path);
    const response = await this.fetchHeaders(url, { Authorization: `Bearer ${await this.accessToken()}` });
    assertNotRedirect(response, 'GET', url);
    if (!response.ok) {
      void response.body?.cancel().catch(() => undefined);
      throw new GraphHttpError({ status: response.status, method: 'GET', url, requestId: requestIdFrom(response.headers) });
    }
    return streamOf(response);
  }

  /**
   * Opens a pre-authenticated download address from SharePoint or OneDrive as a stream, WITHOUT the access token
   * (the same addresses as downloadPreauthenticated). The timeout covers the answer's headers only.
   */
  async openPreauthenticated(location: string): Promise<OpenedStream> {
    const parsed = preauthenticatedUrl(location, isSharePointHost);
    const response = await this.fetchHeaders(parsed.toString(), {});
    if (!response.ok) {
      void response.body?.cancel().catch(() => undefined);
      throw new GraphHttpError({ status: response.status, method: 'GET', url: `${parsed.origin}/`, requestId: requestIdFrom(response.headers) });
    }
    return streamOf(response);
  }

  /**
   * Sends one piece of a file to an upload session's address (OneDrive and SharePoint: a host under sharepoint.com;
   * Outlook: outlook.office.com or outlook.office365.com), WITHOUT the access token: the address carries its own.
   * Any other address is refused before a request is made. Never retried. Errors name the host only, never the address.
   */
  async putUploadSessionPiece(location: string, bytes: Uint8Array, start: number, total: number): Promise<GraphResponse<unknown>> {
    const parsed = preauthenticatedUrl(location, host => isSharePointHost(host) || OUTLOOK_UPLOAD_HOSTS.has(host));
    const end = start + bytes.byteLength - 1;
    const response = await this.fetchImpl(parsed.toString(), {
      method: 'PUT',
      headers: { 'Content-Range': `bytes ${start}-${end}/${total}`, 'Content-Type': 'application/octet-stream' },
      body: bytes,
      redirect: 'manual',
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    if (!response.ok) {
      void response.body?.cancel().catch(() => undefined);
      throw new GraphHttpError({ status: response.status, method: 'PUT', url: `${parsed.origin}/`, requestId: requestIdFrom(response.headers) });
    }
    return { data: await readResponseBody(response), status: response.status };
  }

  /** A GET whose timeout ends when the answer's headers have come. Redirects are never followed. */
  private async fetchHeaders(url: string, headers: Record<string, string>): Promise<Response> {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), this.timeoutMs);
    try {
      return await this.fetchImpl(url, { method: 'GET', headers, redirect: 'manual', signal: controller.signal });
    } finally {
      clearTimeout(timer);
    }
  }

  /** URL for a `directoryObjects/{id}` reference, used by `$ref` membership calls. */
  directoryObjectUrl(id: string): string {
    return `${this.baseUrl}/directoryObjects/${pathSegment(id, 'id')}`;
  }

  async getTokenMetadata(): Promise<{ authMethod: string; tenantId?: string; expiresAt?: string }> {
    if (this.staticAccessToken) {
      return { authMethod: 'access_token', tenantId: this.tenantId };
    }

    const token = await this.fetchClientCredentialsToken();
    return {
      authMethod: 'client_credentials',
      tenantId: this.tenantId,
      expiresAt: new Date(token.expiresAt).toISOString(),
    };
  }

  private async accessToken(): Promise<string> {
    if (this.staticAccessToken) {
      return this.staticAccessToken;
    }

    if (this.refreshToken) {
      return (await this.fetchDelegatedToken()).accessToken;
    }

    return (await this.fetchClientCredentialsToken()).accessToken;
  }

  /**
   * Mint a short-lived DELEGATED access token via the refresh_token grant
   * (confidential client). Acts on-behalf-of the consenting user, bounded by
   * their roles. Entra rotates the refresh token on redemption; the newest one
   * is exposed via {@link latestRefreshToken} so the caller can persist it.
   */
  private async fetchDelegatedToken(): Promise<{ accessToken: string; expiresAt: number }> {
    const now = Date.now();
    if (this.cachedToken && this.cachedToken.expiresAt - now > 60_000) {
      return this.cachedToken;
    }

    if (!this.tenantId || !this.clientId || !this.clientSecret || !this.latestRefreshToken) {
      throw new Error(
        'Missing delegated credentials. Set MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET and a refresh token.',
      );
    }

    const url = `${this.authorityHost}/${encodeURIComponent(this.tenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: this.clientId,
      client_secret: this.clientSecret,
      grant_type: 'refresh_token',
      refresh_token: this.latestRefreshToken,
      scope: this.scope,
    });

    const response = await this.fetchImpl(url, {
      method: 'POST',
      headers: {
        Accept: 'application/json',
        'Content-Type': 'application/x-www-form-urlencoded',
      },
      body: body.toString(),
      // Never follow redirects: they would carry the bearer token or client secret elsewhere.
      redirect: 'manual',
      signal: AbortSignal.timeout(this.timeoutMs),
    });

    assertNotRedirect(response, 'POST', url);
    const responseBody = response.ok ? await readResponseBody(response) : await readErrorBodyOrNothing(response);
    if (!response.ok) {
      throw new GraphHttpError({
        status: response.status,
        method: 'POST',
        url,
        payload: responseBody,
        requestId: requestIdFrom(response.headers),
        fallbackMessage: typeof responseBody === 'string' ? responseBody : undefined,
      });
    }

    const token = responseBody as OAuthToken;
    if (!token.access_token) {
      throw new Error('Microsoft delegated token response did not include access_token.');
    }
    // Persist the rotated refresh token for the next mint / caller persistence.
    if (token.refresh_token) {
      this.latestRefreshToken = token.refresh_token;
    }

    this.cachedToken = {
      accessToken: token.access_token,
      expiresAt: now + Math.max(1, Number(token.expires_in ?? 3600)) * 1000,
    };
    return this.cachedToken;
  }

  private async fetchClientCredentialsToken(): Promise<{ accessToken: string; expiresAt: number }> {
    const now = Date.now();
    if (this.cachedToken && this.cachedToken.expiresAt - now > 60_000) {
      return this.cachedToken;
    }

    if (!this.tenantId || !this.clientId || !this.clientSecret) {
      throw new Error(
        'Missing Microsoft Graph credentials. Set MS_TENANT_ID, MS_CLIENT_ID and MS_CLIENT_SECRET, or set MS_ACCESS_TOKEN.',
      );
    }

    const url = `${this.authorityHost}/${encodeURIComponent(this.tenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: this.clientId,
      client_secret: this.clientSecret,
      grant_type: 'client_credentials',
      scope: this.scope,
    });

    const response = await this.fetchImpl(url, {
      method: 'POST',
      headers: {
        Accept: 'application/json',
        'Content-Type': 'application/x-www-form-urlencoded',
      },
      body: body.toString(),
      // Never follow redirects: they would carry the bearer token or client secret elsewhere.
      redirect: 'manual',
      signal: AbortSignal.timeout(this.timeoutMs),
    });

    assertNotRedirect(response, 'POST', url);
    const responseBody = response.ok ? await readResponseBody(response) : await readErrorBodyOrNothing(response);
    if (!response.ok) {
      throw new GraphHttpError({
        status: response.status,
        method: 'POST',
        url,
        payload: responseBody,
        requestId: requestIdFrom(response.headers),
        fallbackMessage: typeof responseBody === 'string' ? responseBody : undefined,
      });
    }

    const token = responseBody as OAuthToken;
    if (!token.access_token) {
      throw new Error('Microsoft Graph token response did not include access_token.');
    }

    this.cachedToken = {
      accessToken: token.access_token,
      expiresAt: now + Math.max(1, Number(token.expires_in ?? 3600)) * 1000,
    };
    return this.cachedToken;
  }

  private url(path: string, query: Record<string, GraphQueryValue> = {}): string {
    if (/^https?:\/\//i.test(path)) {
      // Support absolute @odata.nextLink follow-through, but never send the
      // bearer token to a host other than the configured Graph endpoint.
      const absolute = new URL(path);
      if (absolute.origin !== new URL(this.baseUrl).origin) {
        throw new Error(`Refusing to follow a Graph link to a different origin: ${absolute.origin}`);
      }
      for (const [key, value] of Object.entries(query)) {
        appendQueryValue(absolute.searchParams, key, value);
      }
      return absolute.toString();
    }

    const normalizedPath = path.startsWith('/') ? path : `/${path}`;
    const url = new URL(`${this.baseUrl}${normalizedPath}`);

    for (const [key, value] of Object.entries(query)) {
      appendQueryValue(url.searchParams, key, value);
    }

    return url.toString();
  }
}

async function readResponseBody(response: Response): Promise<unknown> {
  if (response.status === 204) {
    return null;
  }

  const text = await response.text();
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

/**
 * Error bodies are read up to MAX_ERROR_BODY_BYTES; JSON is parsed only when
 * complete, otherwise the (redacted, truncated) text is reported.
 */
/**
 * The error body, or undefined when it cannot be read: the status and headers have been received, so the HTTP error
 * (with its status and request id) is still raised rather than lost to a failed read.
 */
async function readErrorBodyOrNothing(response: Response): Promise<unknown> {
  try {
    return await readErrorBody(response);
  } catch {
    return undefined;
  }
}

async function readErrorBody(response: Response): Promise<unknown> {
  const { text, exceeded } = await readTextUpTo(response, MAX_ERROR_BODY_BYTES);
  if (!text) {
    return null;
  }
  const contentType = response.headers.get('content-type') ?? '';
  if (!exceeded && contentType.includes('application/json')) {
    try {
      return JSON.parse(text) as unknown;
    } catch {
      return text;
    }
  }
  return text;
}

async function readTextUpTo(response: Response, limit: number): Promise<{ text: string; exceeded: boolean }> {
  const { bytes, exceeded } = await readBytesUpTo(response, limit);
  return { text: bytes.toString('utf8'), exceeded };
}

/** A file opened as a stream: its bytes as they arrive, and the content type and length the answer gives. */
export interface OpenedStream {
  body: ReadableStream<Uint8Array>;
  contentType?: string;
  sizeBytes?: number;
}

function streamOf(response: Response): OpenedStream {
  const contentType = response.headers.get('content-type')?.trim();
  const length = response.headers.get('content-length');
  const size = length !== null && /^\d{1,15}$/.test(length) ? Number(length) : undefined;
  return {
    body: response.body ?? new ReadableStream<Uint8Array>({ start: controller => controller.close() }),
    ...(contentType ? { contentType } : {}),
    ...(size === undefined ? {} : { sizeBytes: size }),
  };
}

/** The hosts Outlook gives as an attachment upload session's address. */
const OUTLOOK_UPLOAD_HOSTS: ReadonlySet<string> = new Set(['outlook.office.com', 'outlook.office365.com']);

function isSharePointHost(host: string): boolean {
  return host.endsWith('.sharepoint.com');
}

/** A pre-authenticated address: https on the default port, no user info, and a host `allowed` takes. */
function preauthenticatedUrl(location: string, allowed: (host: string) => boolean): URL {
  let parsed: URL;
  try {
    parsed = new URL(location);
  } catch {
    throw new Error('The address is not a URL.');
  }
  const host = parsed.hostname.toLowerCase();
  if (parsed.protocol !== 'https:' || parsed.port !== '' || parsed.username !== '' || parsed.password !== '' || !allowed(host)) {
    throw new Error('Refusing an address outside SharePoint and Outlook.');
  }
  return parsed;
}

/** A download that was larger than its limit: nothing of it is kept. */
export class DownloadTooLargeError extends Error {
  constructor() {
    super('The file is larger than the limit.');
    this.name = 'DownloadTooLargeError';
  }
}

async function readBytesUpTo(response: Response, limit: number): Promise<{ bytes: Buffer; exceeded: boolean }> {
  if (!response.body) {
    return { bytes: Buffer.alloc(0), exceeded: false };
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
  return { bytes: Buffer.concat(chunks), exceeded };
}

function isRedirect(status: number): boolean {
  return status >= 300 && status < 400 && status !== 304;
}

/** Redirects are not followed (see `redirect: 'manual'`); report them as an error. */
function assertNotRedirect(response: Response, method: string, url: string): void {
  if (!isRedirect(response.status)) {
    return;
  }
  void response.body?.cancel().catch(() => undefined);
  throw new GraphHttpError({
    status: response.status,
    method,
    url,
    requestId: requestIdFrom(response.headers),
    fallbackMessage: 'Microsoft Graph responded with a redirect; redirects are not followed.',
  });
}

function extractNextLink(body: unknown): string | undefined {
  if (!body || typeof body !== 'object') {
    return undefined;
  }
  const next = (body as Record<string, unknown>)['@odata.nextLink'];
  return typeof next === 'string' ? next : undefined;
}

function appendQueryValue(searchParams: URLSearchParams, key: string, value: GraphQueryValue): void {
  if (value === undefined || value === null || value === '') {
    return;
  }

  if (Array.isArray(value)) {
    for (const item of value) {
      appendQueryValue(searchParams, key, item);
    }
    return;
  }

  searchParams.set(key, String(value));
}

function trimTrailingSlash(value: string): string {
  // Linear scan instead of /\/+$/ (which backtracks polynomially on long runs of '/').
  let end = value.length;
  while (end > 0 && value.charCodeAt(end - 1) === 47 /* '/' */) end -= 1;
  return value.slice(0, end);
}

function assertSafeBaseUrl(baseUrl: string): void {
  let parsed: URL;
  try {
    parsed = new URL(baseUrl);
  } catch {
    throw new Error(`MS_GRAPH_BASE_URL is not a valid URL: ${baseUrl}`);
  }

  if (parsed.protocol === 'https:') {
    return;
  }

  if (parsed.protocol === 'http:' && isLocalHost(parsed.hostname)) {
    return;
  }

  throw new Error(
    `Refusing to send Microsoft Graph credentials over ${parsed.protocol}//. Use https:// (loopback http:// is allowed for local mocks).`,
  );
}

function isLocalHost(hostname: string): boolean {
  return hostname === 'localhost' || hostname === '127.0.0.1' || hostname === '::1';
}
