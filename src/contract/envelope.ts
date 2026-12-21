// Helpers both sides use to take a request in and to refuse one.

import { CALL_REFUSALS, type CallRefusalCode } from './refusals';
import { fits, type Shape } from './shape';
import type { Operation, Refusal, TagVersion } from './schema';
import { CONTRACT_VERSION, isCompatible } from './version';

export function refuse(code: Exclude<CallRefusalCode, 'tag_list_stale'>, retryAfterSeconds?: number): Refusal {
  const rule = CALL_REFUSALS.get(code);
  if (rule === undefined) throw new Error('unknown refusal code');
  const refusal: Refusal['refusal'] = { code, kind: rule.kind };
  if (retryAfterSeconds !== undefined) refusal.retryAfterSeconds = retryAfterSeconds;
  return { contract: CONTRACT_VERSION, ok: false, refusal };
}

/** `tag_list_stale`, carrying the newest tag list version the side holds, or null when it holds none. */
export function refuseStale(newest: TagVersion | null): Refusal {
  return { contract: CONTRACT_VERSION, ok: false, refusal: { code: 'tag_list_stale', kind: 'refused', newest } };
}

/**
 * Checks a request in the order every side must: the version first, because a
 * message from another major version may have another shape, then the shape.
 */
export function takeRequest<Req, Res>(
  operation: Operation<Req, Res>,
  value: unknown,
): { ok: true; request: Req } | { ok: false; refusal: Refusal } {
  if (typeof value === 'object' && value !== null && 'contract' in value && typeof value.contract === 'string') {
    if (!isCompatible(value.contract)) return { ok: false, refusal: refuse('version_unsupported') };
  }
  if (!fits(operation.request as Shape<Req>, value)) return { ok: false, refusal: refuse('invalid_request') };
  return { ok: true, request: value };
}
