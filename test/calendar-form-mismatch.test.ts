import { describe, expect, it, vi } from 'vitest';

// An answer that does not fit the form, as if the mapping had a mistake.
vi.mock('../src/graph/calendar.js', async importOriginal => {
  const actual = await importOriginal<typeof import('../src/graph/calendar.js')>();
  return { ...actual, listEventsInForm: async () => ({ period: { from: '2026-12-07', to: '2026-12-14' }, total: 'many' }) };
});

const { createMicrosoft365Gateway, OUTPUT_NOT_IN_FORM_NOTE } = await import('../src/gateway.js');

describe('an answer that does not fit its form', () => {
  it('goes on as text only, without structuredContent, marked as an error for the protocol only', async () => {
    const gateway = createMicrosoft365Gateway({
      accessToken: 'delegated-token-0123456789abcdef',
      policy: { access: 'delegated' },
      fetchImpl: async () => Response.json({ value: [] }),
    });
    const result = await gateway.callTool('list_events', { start: '2026-12-07', end: '2026-12-14' });
    expect(result.isError).toBe(true);
    expect(result.structuredContent).toBeUndefined();
    expect(result.content[0]!.text).toBe(OUTPUT_NOT_IN_FORM_NOTE);
    expect(JSON.parse(result.content[1]!.text)).toEqual({ period: { from: '2026-12-07', to: '2026-12-14' }, total: 'many' });
  });
});
