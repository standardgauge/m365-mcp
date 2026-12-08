/**
 * Hold Graph work to a caller's deadline. The label check on a listing gives
 * itself a deadline (ListingInspectionBudget); checking it between chunks is not
 * enough, because a request that never answers, or a stream that stops yielding,
 * never reaches the check. These helpers attach the signal to the request, so the
 * SDK's fetch is cancelled, and race every await against it, so the caller is
 * released on time even when the transport ignores the signal.
 */

/** Settle with `p`, or reject with the signal's reason as soon as it aborts. No signal: `p` itself. */
export function untilAborted<T>(p: Promise<T>, signal?: AbortSignal): Promise<T> {
  if (!signal) return p;
  if (signal.aborted) {
    // The abandoned promise may still reject later; don't let that go unhandled.
    p.catch(() => undefined);
    return Promise.reject(signal.reason);
  }
  return new Promise<T>((resolve, reject) => {
    const onAbort = () => {
      p.catch(() => undefined);
      reject(signal.reason);
    };
    signal.addEventListener('abort', onAbort, { once: true });
    p.then(
      (v) => { signal.removeEventListener('abort', onAbort); resolve(v); },
      (e: unknown) => { signal.removeEventListener('abort', onAbort); reject(e); },
    );
  });
}

/** Attach `signal` to a Graph request's fetch options, when there is one and the request takes options. */
export function withSignal<R>(request: R, signal?: AbortSignal): R {
  const r = request as unknown as { options?: (o: { signal: AbortSignal }) => R };
  if (signal && typeof r.options === 'function') return r.options({ signal });
  return request;
}

/**
 * Iterate `stream`, rejecting with the signal's reason when it aborts while a
 * chunk is awaited. On abort the iterator is closed without waiting on it, since
 * a stalled stream may never finish closing.
 */
export async function* chunksUntil(stream: AsyncIterable<unknown>, signal?: AbortSignal): AsyncGenerator<unknown> {
  const it = stream[Symbol.asyncIterator]();
  let done = false;
  try {
    for (;;) {
      const next = await untilAborted(it.next(), signal);
      if (next.done) {
        done = true;
        return;
      }
      yield next.value;
    }
  } finally {
    if (!done) {
      // Destroys a Node stream; a stalled one is released rather than awaited.
      const destroy = (stream as { destroy?: (e?: Error) => void }).destroy;
      if (typeof destroy === 'function') destroy.call(stream);
      it.return?.().catch(() => undefined);
    }
  }
}
