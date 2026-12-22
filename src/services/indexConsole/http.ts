import type { HttpResponseInit } from '@azure/functions';
import { GrantRefused } from '../indexGrants/config.js';

/** The answer to a console route while the feature is off: the route doesn't exist. */
export const NOT_FOUND: HttpResponseInit = { status: 404, jsonBody: { error: 'Not found' } };

/** What a refusal from the console's services becomes on the wire. Never a stack or a token. */
export function refusalResponse(err: unknown): HttpResponseInit | null {
  if (!(err instanceof GrantRefused)) return null;
  const status = new Map<string, number>([
    ['disabled', 404],
    ['not-found', 404],
    ['misconfigured', 400],
    ['identity-mismatch', 403],
    ['stopped', 409],
    ['opt-in-mismatch', 409],
    ['expired', 409],
    ['try-again', 503],
    ['record-unavailable', 503],
    ['released', 409],
    ['refresh-refused', 409],
    ['scope-refused', 409],
  ]).get(err.reason) ?? 500;
  return { status, jsonBody: { error: err.message, reason: err.reason }, headers: { 'Cache-Control': 'no-store' } };
}

export async function jsonBody(request: { json(): Promise<unknown> }): Promise<Record<string, unknown>> {
  const body = await request.json().catch(() => ({}));
  return typeof body === 'object' && body !== null && !Array.isArray(body) ? (body as Record<string, unknown>) : {};
}
