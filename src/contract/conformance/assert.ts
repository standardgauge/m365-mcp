// Assertions for the conformance suite. It runs under any test runner, so it
// brings its own. Messages are fixed text: they never include a value, which
// may be mail text or a question.

import { answerProblems, isRefusal, type Operation, type Refusal } from '../schema';
import type { CallRefusalCode } from '../refusals';

export class ConformanceError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ConformanceError';
  }
}

export function ensure(condition: boolean, message: string): asserts condition {
  if (!condition) throw new ConformanceError(message);
}

/** JSON with object keys sorted, so key order never decides equality. */
function canonical(value: unknown): string {
  return JSON.stringify(value, (_key, v: unknown) => {
    if (typeof v !== 'object' || v === null || Array.isArray(v)) return v;
    return Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)));
  });
}

/** Deep equality, ignoring the order of object keys and not of lists. */
export function same(a: unknown, b: unknown, message: string): void {
  ensure(canonical(a) === canonical(b), message);
}

/**
 * Calls the side and checks the answer against the schema: a result in the
 * result shape, or a refusal this call is allowed to give with the kind its
 * code has. A problem fails the test, naming paths only.
 */
export async function ask<Req, Res, Op extends string>(
  call: (op: Op, request: unknown) => Promise<unknown>,
  op: Op,
  operation: Operation<Req, Res>,
  request: unknown,
): Promise<Res | Refusal> {
  const answer = await call(op, request);
  const problems = answerProblems(operation, answer);
  ensure(problems.length === 0, `${op}: the answer does not fit the schema: ${problems.join('; ')}`);
  return answer as Res | Refusal;
}

export function expectResult<Res>(answer: Res | Refusal, message: string): Res {
  ensure(!isRefusal(answer), `${message}: expected a result, got a refusal`);
  return answer;
}

export function expectRefusal<Res>(answer: Res | Refusal, code: CallRefusalCode, message: string): Refusal {
  ensure(isRefusal(answer), `${message}: expected the refusal ${code}, got a result`);
  ensure(answer.refusal.code === code, `${message}: expected the refusal ${code}, got ${answer.refusal.code}`);
  return answer;
}

export interface ConformanceCase<Side> {
  readonly name: string;
  run(side: Side): Promise<void>;
}
