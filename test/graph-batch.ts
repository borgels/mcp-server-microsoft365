/**
 * A stand-in for Microsoft Graph's JSON batching in tests: `POST {version}/$batch` is taken apart, each sub-request is
 * answered by `handler` as if it had been sent on its own, and the answers come back as `{ responses: [...] }`.
 * Every sub-request is also pushed to `record` (when given), so a test can check the requests a batch carried.
 */
export function withGraphBatch(
  handler: (req: Request) => Response | Promise<Response>,
  record?: Request[],
  /** Changes the answer of the batch request: drop or alter sub-responses. */
  alter?: (responses: Array<{ id: string; status: number; body: unknown }>) => unknown,
) {
  return async (req: Request): Promise<Response> => {
    const url = new URL(req.url);
    if (req.method !== 'POST' || !url.pathname.endsWith('/$batch')) return handler(req);
    const base = `${url.origin}${url.pathname.slice(0, -'/$batch'.length)}`;
    const { requests } = (await req.clone().json()) as {
      requests: Array<{ id: string; method: string; url: string; body?: unknown; headers?: Record<string, string> }>;
    };
    const responses: Array<{ id: string; status: number; body: unknown }> = [];
    for (const sub of requests) {
      const inner = new Request(`${base}${sub.url}`, {
        method: sub.method,
        headers: { authorization: req.headers.get('authorization') ?? '', ...(sub.headers ?? {}) },
        ...(sub.body === undefined ? {} : { body: JSON.stringify(sub.body) }),
      });
      record?.push(inner.clone());
      const res = await handler(inner);
      const text = await res.text();
      let body: unknown = null;
      try {
        body = text ? JSON.parse(text) : null;
      } catch {
        body = text;
      }
      responses.push({ id: sub.id, status: res.status, body });
    }
    return Response.json(alter ? alter(responses) : { responses });
  };
}

/** The sub-requests of every `$batch` request among `requests`, in order. */
export async function batchedRequests(requests: readonly Request[]) {
  const found: Array<{ id: string; method: string; url: string; body?: unknown }> = [];
  for (const req of requests) {
    if (req.method === 'POST' && new URL(req.url).pathname.endsWith('/$batch')) {
      const { requests: subs } = (await req.clone().json()) as { requests: Array<{ id: string; method: string; url: string; body?: unknown }> };
      found.push(...subs);
    }
  }
  return found;
}
