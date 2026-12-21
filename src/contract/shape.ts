// Shapes: a small, dependency-free way to describe a message once and get both
// its TypeScript type and a strict run-time check from the same description.
//
// A problem names the path to the field that failed and what was expected. It
// never includes the value, because a value may be mail text or a question.

export interface Shape<T> {
  /** Adds one line per problem found to `problems`. */
  check(value: unknown, path: string, problems: string[]): void;
  /** Never set. Carries the type for `Infer`. */
  readonly _type?: T;
}

export type Infer<S> = S extends Shape<infer T> ? T : never;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

export function str(opts: { min?: number; max?: number; pattern?: RegExp } = {}): Shape<string> {
  const min = opts.min ?? 1;
  return {
    check(value, path, problems) {
      if (typeof value !== 'string') {
        problems.push(`${path}: expected a string`);
        return;
      }
      if (value.length < min) problems.push(`${path}: shorter than ${min}`);
      if (opts.max !== undefined && value.length > opts.max) problems.push(`${path}: longer than ${opts.max}`);
      if (opts.pattern !== undefined && !opts.pattern.test(value)) problems.push(`${path}: wrong format`);
    },
  };
}

export function int(opts: { min?: number; max?: number } = {}): Shape<number> {
  return {
    check(value, path, problems) {
      if (typeof value !== 'number' || !Number.isSafeInteger(value)) {
        problems.push(`${path}: expected an integer`);
        return;
      }
      if (opts.min !== undefined && value < opts.min) problems.push(`${path}: below ${opts.min}`);
      if (opts.max !== undefined && value > opts.max) problems.push(`${path}: above ${opts.max}`);
    },
  };
}

export function bool(): Shape<boolean> {
  return {
    check(value, path, problems) {
      if (typeof value !== 'boolean') problems.push(`${path}: expected true or false`);
    },
  };
}

export function oneOf<const V extends readonly string[]>(values: V): Shape<V[number]> {
  const allowed = new Set<string>(values);
  return {
    check(value, path, problems) {
      if (typeof value !== 'string' || !allowed.has(value)) problems.push(`${path}: not one of the allowed values`);
    },
  };
}

export function lit<const V extends string | boolean>(literal: V): Shape<V> {
  return {
    check(value, path, problems) {
      if (value !== literal) problems.push(`${path}: not the expected value`);
    },
  };
}

export function nullable<T>(inner: Shape<T>): Shape<T | null> {
  return {
    check(value, path, problems) {
      if (value !== null) inner.check(value, path, problems);
    },
  };
}

export function arr<T>(item: Shape<T>, opts: { min?: number; max?: number } = {}): Shape<T[]> {
  return {
    check(value, path, problems) {
      if (!Array.isArray(value)) {
        problems.push(`${path}: expected a list`);
        return;
      }
      if (opts.min !== undefined && value.length < opts.min) problems.push(`${path}: fewer than ${opts.min} entries`);
      if (opts.max !== undefined && value.length > opts.max) problems.push(`${path}: more than ${opts.max} entries`);
      value.forEach((entry: unknown, i) => item.check(entry, `${path}[${i}]`, problems));
    },
  };
}

type Fields = Record<string, Shape<unknown>>;
type Required<F extends Fields> = { [K in keyof F]: Infer<F[K]> };
type Optional<F extends Fields> = { [K in keyof F]?: Infer<F[K]> };
type Flatten<T> = { [K in keyof T]: T[K] };

/**
 * An object with exactly these fields. A field that isn't listed is a problem,
 * so a message can't carry anything the contract doesn't name.
 */
export function obj<R extends Fields, O extends Fields = Record<never, never>>(
  required: R,
  optional?: O,
): Shape<Flatten<Required<R> & Optional<O>>> {
  const req = new Map<string, Shape<unknown>>(Object.entries(required));
  const opt = new Map<string, Shape<unknown>>(Object.entries(optional ?? {}));
  return {
    check(value, path, problems) {
      if (!isRecord(value)) {
        problems.push(`${path}: expected an object`);
        return;
      }
      const present = new Map<string, unknown>(Object.entries(value));
      for (const [key, shape] of req) {
        if (!present.has(key)) problems.push(`${path}.${key}: missing`);
        else shape.check(present.get(key), `${path}.${key}`, problems);
      }
      for (const [key, shape] of opt) {
        if (present.has(key)) shape.check(present.get(key), `${path}.${key}`, problems);
      }
      for (const key of present.keys()) {
        // The key itself is reported only when it is one the shape knows, so an
        // unexpected key that happens to be text never reaches a problem line.
        if (!req.has(key) && !opt.has(key)) problems.push(`${path}: unexpected field`);
      }
    },
  };
}

/** One of several object shapes, picked by the value of `tag`. */
export function variants<const K extends string, M extends Record<string, Shape<unknown>>>(
  tag: K,
  members: M,
): Shape<{ [V in keyof M]: Infer<M[V]> }[keyof M]> {
  const byTag = new Map<string, Shape<unknown>>(Object.entries(members));
  return {
    check(value, path, problems) {
      if (!isRecord(value)) {
        problems.push(`${path}: expected an object`);
        return;
      }
      const which = new Map<string, unknown>(Object.entries(value)).get(tag);
      const shape = typeof which === 'string' ? byTag.get(which) : undefined;
      if (shape === undefined) {
        problems.push(`${path}.${tag}: not one of the allowed values`);
        return;
      }
      shape.check(value, path, problems);
    },
  };
}

/** Problems with `value` against `shape`, or an empty list when it fits. */
export function problemsOf<T>(shape: Shape<T>, value: unknown, root = '$'): string[] {
  const problems: string[] = [];
  shape.check(value, root, problems);
  return problems;
}

export function fits<T>(shape: Shape<T>, value: unknown): value is T {
  return problemsOf(shape, value).length === 0;
}
