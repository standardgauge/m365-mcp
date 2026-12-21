/**
 * An in-memory stand-in for @azure/data-tables, enough of it for the settings
 * services, agent keys and the audit log to run unmodified in a test:
 *
 *   jest.mock('@azure/data-tables', () => jest.requireActual('./fixtures/memoryTables').dataTablesModule);
 *
 * Tables must be created before use, as in the real service, so wiping them
 * (`memoryTables.clear()`) looks like a fresh storage account. Filters support
 * the `X eq 'v'` conjunctions this codebase writes; anything else is a test
 * failure rather than a silent match-all.
 */

type Entity = Record<string, unknown> & { partitionKey: string; rowKey: string };

function notFound(code = 'ResourceNotFound'): Error {
  return Object.assign(new Error(code), { statusCode: 404, code });
}

class MemoryTables {
  readonly tables = new Map<string, Map<string, Entity>>();
  /** Called before every write; throw from it to inject a failure. */
  beforeWrite: ((table: string, op: string, entity: { partitionKey: string; rowKey: string }) => void) | null = null;
  /**
   * Called after a write has been stored; throw from it to model a write that
   * committed but whose response was lost.
   */
  afterWrite: ((table: string, op: string, entity: { partitionKey: string; rowKey: string }) => void) | null = null;
  /** Awaited before every single-row read; use it to stall a caller between taking the lease and writing. */
  beforeGet: ((table: string, entity: { partitionKey: string; rowKey: string }) => void | Promise<void>) | null = null;
  /** Awaited before every list of a table; use it to land a write in the middle of a multi-table read. */
  beforeList: ((table: string, filter: string | undefined) => void | Promise<void>) | null = null;
  /** Awaited before every create, before it checks the row is free; use it to land a competing write between a caller's read and its create. */
  beforeCreate: ((table: string, entity: { partitionKey: string; rowKey: string }) => void | Promise<void>) | null = null;
  /** Awaited before every delete; use it to hold one of several parallel deletes in flight. */
  beforeDelete: ((table: string, entity: { partitionKey: string; rowKey: string }) => void | Promise<void>) | null = null;
  private clock = 0;

  /**
   * Drop every table. The audit log's is recreated empty: auditLog.ts creates
   * its table once per process and would otherwise fail every later write.
   */
  clear(): void {
    this.tables.clear();
    this.tables.set('auditLog', new Map());
  }

  /** Create tables that aren't there yet, as a template would before the app starts. */
  createTables(names: readonly string[]): void {
    for (const name of names) if (!this.tables.has(name)) this.tables.set(name, new Map());
  }

  table(name: string): Map<string, Entity> {
    const t = this.tables.get(name);
    if (!t) throw notFound('TableNotFound');
    return t;
  }

  rows(name: string): Entity[] {
    return [...(this.tables.get(name)?.values() ?? [])];
  }

  stamp(entity: Entity): Entity {
    this.clock++;
    return { ...entity, etag: `W/"${this.clock}"`, timestamp: new Date().toISOString() };
  }
}

export const memoryTables = new MemoryTables();

const key = (pk: string, rk: string) => `${pk}\u0000${rk}`;

function matches(entity: Entity, filter: string | undefined): boolean {
  if (!filter) return true;
  return filter.split(/\s+and\s+/).every((clause) => {
    const m = /^\s*(\w+)\s+eq\s+'((?:[^']|'')*)'\s*$/.exec(clause);
    if (!m) throw new Error(`memoryTables: unsupported filter ${filter}`);
    const field = m[1] === 'PartitionKey' ? 'partitionKey' : m[1] === 'RowKey' ? 'rowKey' : m[1];
    return String(entity[field]) === m[2].replace(/''/g, "'");
  });
}

// If-Match, as the service applies it: a stale ETag is 412 Precondition Failed.
function checkEtag(existing: Entity, etag: string | undefined): void {
  if (etag !== undefined && etag !== '*' && existing.etag !== etag) {
    throw Object.assign(new Error('UpdateConditionNotSatisfied'), { statusCode: 412 });
  }
}

class FakeTableClient {
  constructor(private readonly name: string) {}

  async createTable(): Promise<void> {
    if (memoryTables.tables.has(this.name)) throw Object.assign(new Error('TableAlreadyExists'), { statusCode: 409 });
    memoryTables.tables.set(this.name, new Map());
  }

  async getEntity(pk: string, rk: string): Promise<Entity> {
    await memoryTables.beforeGet?.(this.name, { partitionKey: pk, rowKey: rk });
    const e = memoryTables.table(this.name).get(key(pk, rk));
    if (!e) throw notFound();
    return structuredClone(e);
  }

  private write(op: string, entity: Entity, next: Entity): void {
    memoryTables.beforeWrite?.(this.name, op, entity);
    memoryTables.table(this.name).set(key(entity.partitionKey, entity.rowKey), memoryTables.stamp(next));
    memoryTables.afterWrite?.(this.name, op, entity);
  }

  async createEntity(entity: Entity): Promise<void> {
    await memoryTables.beforeCreate?.(this.name, entity);
    if (memoryTables.table(this.name).has(key(entity.partitionKey, entity.rowKey))) {
      throw Object.assign(new Error('EntityAlreadyExists'), { statusCode: 409 });
    }
    this.write('create', entity, structuredClone(entity));
  }

  async upsertEntity(entity: Entity, mode: 'Replace' | 'Merge' = 'Merge'): Promise<void> {
    const existing = memoryTables.table(this.name).get(key(entity.partitionKey, entity.rowKey));
    const base = mode === 'Merge' && existing ? existing : {};
    const { etag: _e, timestamp: _t, ...rest } = { ...base, ...structuredClone(entity) } as Entity;
    this.write('upsert', entity, rest as Entity);
  }

  async updateEntity(entity: Entity, mode: 'Replace' | 'Merge' = 'Merge', opts: { etag?: string } = {}): Promise<void> {
    const existing = memoryTables.table(this.name).get(key(entity.partitionKey, entity.rowKey));
    if (!existing) throw notFound();
    checkEtag(existing, opts.etag);
    const { etag: _e, timestamp: _t, ...rest } = { ...(mode === 'Merge' ? existing : {}), ...structuredClone(entity) } as Entity;
    this.write('update', entity, rest as Entity);
  }

  async deleteEntity(pk: string, rk: string, opts: { etag?: string } = {}): Promise<void> {
    await memoryTables.beforeDelete?.(this.name, { partitionKey: pk, rowKey: rk });
    const t = memoryTables.table(this.name);
    memoryTables.beforeWrite?.(this.name, 'delete', { partitionKey: pk, rowKey: rk });
    const existing = t.get(key(pk, rk));
    if (!existing) throw notFound();
    checkEtag(existing, opts.etag);
    t.delete(key(pk, rk));
    memoryTables.afterWrite?.(this.name, 'delete', { partitionKey: pk, rowKey: rk });
  }

  listEntities(opts: { queryOptions?: { filter?: string } } = {}): AsyncIterable<Entity> {
    const name = this.name;
    return {
      [Symbol.asyncIterator]: async function* () {
        await memoryTables.beforeList?.(name, opts.queryOptions?.filter);
        const rows = [...memoryTables.table(name).values()];
        for (const e of rows) if (matches(e, opts.queryOptions?.filter)) yield structuredClone(e);
      },
    };
  }

  async submitTransaction(actions: Array<[string, Entity]>): Promise<void> {
    for (const [op, e] of actions) {
      if (op === 'delete') await this.deleteEntity(e.partitionKey, e.rowKey);
      else await this.upsertEntity(e, 'Replace');
    }
  }
}

class FakeTableServiceClient {
  async createTable(name: string): Promise<void> {
    await new FakeTableClient(name).createTable();
  }
}

function odata(strings: TemplateStringsArray, ...values: unknown[]): string {
  return strings.reduce((out, s, i) => out + s + (i < values.length ? `'${String(values.at(i)).replace(/'/g, "''")}'` : ''), '');
}

export const dataTablesModule = {
  TableClient: Object.assign(FakeTableClient, {
    fromConnectionString: (_conn: string, table: string) => new FakeTableClient(table),
  }),
  TableServiceClient: Object.assign(FakeTableServiceClient, {
    fromConnectionString: () => new FakeTableServiceClient(),
  }),
  odata,
};
