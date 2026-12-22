/**
 * The change feed's per-grant request limit.
 *
 * Every Graph request the feed makes for a grant goes through one limiter
 * keyed by that grant's id, shared by every readChanges call in this process.
 * Two folders of the same mailbox read at once share its two slots; they do
 * not get two each. The limit sits on the Graph client, not on the phases
 * that use it, so a new phase or a label check added later is held to it
 * without anyone remembering to pass a concurrency.
 *
 * A slot is held from the moment a request is sent until its response is in
 * hand. For a streamed body (a file read for its label), that is until the
 * stream has been read to the end, or the reader stops early.
 *
 * The slots are per server process. The grant lease (grantLease.ts) makes one
 * process the only one reading a grant across replicas, and every request
 * checks that fence once it has a slot and before it is sent, so the two
 * slots are the grant's whole budget.
 */

import type { GraphLike } from '../immutableIds.js';
import type { GrantFence } from './grantLease.js';

/** At most this many Graph requests in flight per grant, to leave the owner's own quota for the owner. */
export const GRANT_CONCURRENCY = 2;

/** The request-builder methods that send a request. Everything else only shapes it. */
const SENDS = new Set<PropertyKey>(['get', 'post', 'put', 'patch', 'delete', 'del', 'getStream', 'putStream']);

class GrantSlots {
  private free = GRANT_CONCURRENCY;
  private readonly waiting: Array<() => void> = [];

  constructor(private readonly onIdle: () => void) {}

  async acquire(): Promise<() => void> {
    if (this.free > 0) this.free--;
    else await new Promise<void>((resolve) => this.waiting.push(resolve));
    let released = false;
    return () => {
      if (released) return;
      released = true;
      const next = this.waiting.shift();
      if (next) next();
      else if (++this.free === GRANT_CONCURRENCY) this.onIdle();
    };
  }
}

const byGrant = new Map<string, GrantSlots>();

function slotsFor(grantId: string): GrantSlots {
  let slots = byGrant.get(grantId);
  if (!slots) {
    const created = new GrantSlots(() => {
      if (byGrant.get(grantId) === created) byGrant.delete(grantId);
    });
    byGrant.set(grantId, created);
    slots = created;
  }
  return slots;
}

/** How many grants have a request in flight or waiting. For tests. */
export function activeGrantLimiters(): number {
  return byGrant.size;
}

function isAsyncIterable(x: unknown): x is AsyncIterable<unknown> {
  return typeof (x as { [Symbol.asyncIterator]?: unknown } | null)?.[Symbol.asyncIterator] === 'function';
}

async function* holdUntilRead(stream: AsyncIterable<unknown>, release: () => void): AsyncGenerator<unknown> {
  try {
    yield* stream;
  } finally {
    release();
  }
}

async function send(grantId: string, fence: GrantFence, run: () => unknown, streamed: boolean): Promise<unknown> {
  const release = await slotsFor(grantId).acquire();
  let result: unknown;
  try {
    // After the slot: the wait for one can be long, and the lease is checked as of sending.
    fence.assertCanSend();
    result = await run();
  } catch (err) {
    release();
    throw err;
  }
  if (streamed && isAsyncIterable(result)) return holdUntilRead(result, release);
  release();
  return result;
}

/** `graph`, with every request it sends held to the grant's shared limit and fenced by its lease. */
export function limitToGrant(graph: GraphLike, grantId: string, fence: GrantFence): GraphLike {
  return {
    api: (path: string) => {
      const request = graph.api(path);
      const proxy: typeof request = new Proxy(request, {
        get(target, prop) {
          const value: unknown = Reflect.get(target, prop, target);
          if (typeof value !== 'function') return value;
          const fn = value as (...args: unknown[]) => unknown;
          if (SENDS.has(prop)) {
            return (...args: unknown[]) => send(grantId, fence, () => fn.apply(target, args), prop === 'getStream');
          }
          // Builder methods return the request for chaining; keep the chain on the proxy.
          return (...args: unknown[]) => {
            const out = fn.apply(target, args);
            return out === target ? proxy : out;
          };
        },
      });
      return proxy;
    },
  } as GraphLike;
}
