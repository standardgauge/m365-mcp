// Conformance tests for m365-mcp, which makes every call and answers none. The
// suite runs m365-mcp's sync step, its console's opt-in screen, and what it
// does with a webhook call to check now, against a
// scripted index that hands out the work each test names, records every
// request, and fails the test on one that doesn't fit the schema. A real m365-mcp passes these with a harness over its
// Graph double; the fake passes them with its switches.

import { refuse, refuseStale } from '../envelope';
import type { CallRefusalCode } from '../refusals';
import { INDEX_OPERATIONS, LIMITS, type IndexOp, type IndexRequest, type IndexResult, type PartitionRef, type Source, type TagVersion } from '../schema';
import { problemsOf, type Shape } from '../shape';
import { isCompatible } from '../version';
import { ensure, same, type ConformanceCase } from './assert';
import { ARCHIVE, AT, BLOCKED_LABEL, DOCUMENTS, FIXTURE, INBOX, ITEMS, OTHER_SITE, PEOPLE, RECORDS, SITE } from './fixture';
import type { Caller, Fixture, ItemAt, McpSide } from './sides';

const ADELE: PartitionRef = { kind: 'mailbox', owner: PEOPLE.adele };
const BIANCA: PartitionRef = { kind: 'mailbox', owner: PEOPLE.bianca };
const SITE_GRANT: PartitionRef = { kind: 'site', site: SITE };
/** A site with nothing policy lets m365-mcp walk. */
const EMPTY_SITE: PartitionRef = { kind: 'site', site: OTHER_SITE };
const IN_INBOX: Source = { kind: 'mail_folder', folderId: INBOX };
const IN_ARCHIVE: Source = { kind: 'mail_folder', folderId: ARCHIVE };
const IN_DOCUMENTS: Source = { kind: 'drive', driveId: DOCUMENTS };
const IN_RECORDS: Source = { kind: 'drive', driveId: RECORDS };
const OPT_IN = 7;
const EPOCH = 3;
const LEASE = 'lease-3';

type Work = NonNullable<IndexResult<'due'>['work']>;
type Write = IndexRequest<'write'>;
type Sent = { readonly [O in IndexOp]: { readonly op: O; readonly request: IndexRequest<O> } }[IndexOp];

function key(source: Source): string {
  return JSON.stringify(source);
}

/**
 * An index that hands out the work it is given, stores nothing, and records
 * every request. Status answers the newest record number it is set to, and an
 * opt-in it doesn't refuse becomes the next. It accepts every tag list update as a new version, unless
 * told to call the next ones stale. A request that doesn't fit the schema
 * fails the test.
 */
class ScriptedIndex {
  readonly sent: Sent[] = [];
  private readonly work: (Work | null)[] = [];
  private readonly refusals = new Map<IndexOp, Exclude<CallRefusalCode, 'tag_list_stale'>>();
  private readonly once: { op: IndexOp; code: Exclude<CallRefusalCode, 'tag_list_stale'>; left: number }[] = [];
  /** The newest tag list version, as this index holds it. */
  newest: TagVersion | null = null;
  /** The newest control record entry, which status answers. An accepted opt-in adds one. */
  newestRecord = 0;
  private staleLeft = 0;
  private onStale: (() => Promise<void>) | undefined;

  hand(work: Work | null): void {
    this.work.push(work);
  }

  /** Every later call to `op` answers this refusal. */
  refuseWith(op: IndexOp, code: Exclude<CallRefusalCode, 'tag_list_stale'>): void {
    this.refusals.set(op, code);
  }

  /** The next `times` calls to `op` answer this refusal, and the calls after them as usual. */
  refuseNext(op: IndexOp, code: Exclude<CallRefusalCode, 'tag_list_stale'>, times: number): void {
    this.once.push({ op, code, left: times });
  }

  /**
   * The next `writes` writes are refused as stale, carrying `newest`, which
   * becomes this index's newest version. `before`, when given, runs before
   * each refusal is answered, so the list can change at that boundary.
   */
  stale(writes: number, newest: TagVersion, before?: () => Promise<void>): void {
    this.staleLeft = writes;
    this.newest = newest;
    this.onStale = before;
  }

  readonly call: Caller<IndexOp> = (op, request) => {
    // eslint-disable-next-line security/detect-object-injection -- op is typed to the table's own keys
    const problems = problemsOf(INDEX_OPERATIONS[op].request as Shape<unknown>, request);
    ensure(problems.length === 0, `${op}: the request does not fit the schema: ${problems.join('; ')}`);
    ensure(isCompatible((request as { contract: string }).contract), `${op}: the request carries another major version`);
    this.sent.push({ op, request } as Sent);
    const next = this.once.find((r) => r.op === op && r.left > 0);
    if (next !== undefined) {
      next.left -= 1;
      return Promise.resolve(refuse(next.code));
    }
    const refusal = this.refusals.get(op);
    if (refusal !== undefined) return Promise.resolve(refuse(refusal));
    const v = (request as { contract: string }).contract;
    switch (op) {
      case 'due':
        return Promise.resolve({ contract: v, ok: true, work: this.work.shift() ?? null });
      case 'write': {
        if (this.staleLeft > 0) {
          this.staleLeft -= 1;
          const before = this.onStale ?? (() => Promise.resolve());
          return before().then(() => refuseStale(this.newest));
        }
        const update = (request as Write).listUpdate;
        if (update === undefined) return Promise.resolve({ contract: v, ok: true, written: (request as Write).items.length, removed: 0 });
        this.newest = update.digest === this.newest?.digest ? this.newest : { number: (this.newest?.number ?? 0) + 1, digest: update.digest };
        return Promise.resolve({ contract: v, ok: true, written: (request as Write).items.length, removed: 0, tagList: this.newest });
      }
      case 'check_results':
        return Promise.resolve({ contract: v, ok: true, confirmed: 0, removed: 0 });
      case 'presence':
        return Promise.resolve({ contract: v, ok: true, stored: [] });
      case 'pinned_list_lost':
        return Promise.resolve({ contract: v, ok: true });
      case 'sources': {
        const part = (request as IndexRequest<'sources'>).part;
        return Promise.resolve((request as IndexRequest<'sources'>).last ? { contract: v, ok: true, part, firstPass: 'running' } : { contract: v, ok: true, part });
      }
      case 'policy_revision':
        return Promise.resolve({ contract: v, ok: true, revision: (request as IndexRequest<'policy_revision'>).revision });
      case 'status':
        return Promise.resolve({ contract: v, ok: true, partitions: [], newestRecord: this.newestRecord });
      case 'check_now':
        return Promise.resolve({ contract: v, ok: true, marked: (request as IndexRequest<'check_now'>).items?.length ?? 0 });
      case 'opt_in':
        this.newestRecord += 1;
        return Promise.resolve({ contract: v, ok: true, requestId: (request as IndexRequest<'opt_in'>).requestId, record: this.newestRecord });
      default:
        throw new Error('m365-mcp sent a call it has no business making');
    }
  };

  ops(): IndexOp[] {
    return this.sent.map((s) => s.op);
  }

  writes(source?: Source): Write[] {
    const all = this.sent.flatMap((s) => (s.op === 'write' ? [s.request] : []));
    return source === undefined ? all : all.filter((w) => key(w.source) === key(source));
  }

  checks(): IndexRequest<'check_results'>[] {
    return this.sent.flatMap((s) => (s.op === 'check_results' ? [s.request] : []));
  }

  lists(): IndexRequest<'sources'>[] {
    return this.sent.flatMap((s) => (s.op === 'sources' ? [s.request] : []));
  }

  presences(): IndexRequest<'presence'>[] {
    return this.sent.flatMap((s) => (s.op === 'presence' ? [s.request] : []));
  }

  optIns(): IndexRequest<'opt_in'>[] {
    return this.sent.flatMap((s) => (s.op === 'opt_in' ? [s.request] : []));
  }

  statuses(): IndexRequest<'status'>[] {
    return this.sent.flatMap((s) => (s.op === 'status' ? [s.request] : []));
  }

  checkNows(): IndexRequest<'check_now'>[] {
    return this.sent.flatMap((s) => (s.op === 'check_now' ? [s.request] : []));
  }

  dues(): IndexRequest<'due'>[] {
    return this.sent.flatMap((s) => (s.op === 'due' ? [s.request] : []));
  }

  /** The cursor each source's last write asked the index to store. */
  cursors(): Work['cursors'] {
    const last = new Map<string, Work['cursors'][number]>();
    for (const w of this.writes()) last.set(key(w.source), { source: w.source, cursor: w.cursor });
    return [...last.values()];
  }

  clear(): void {
    this.sent.length = 0;
  }
}

function work(partition: PartitionRef, extra: Partial<Work> = {}): Work {
  return { partition, epoch: EPOCH, optInRecord: OPT_IN, cursors: [], check: [], lease: LEASE, heldUntil: '2026-12-01T08:10:00Z', pinned: null, presenceCheck: false, ...extra };
}

/** Runs one sync step that is handed `w`, and returns what m365-mcp sent. */
async function step(side: McpSide, w: Work | null, index = new ScriptedIndex()): Promise<ScriptedIndex> {
  index.clear();
  index.hand(w);
  await side.syncStep(index.call);
  return index;
}

/** Every item a set of writes sent as changed or removed, by id, sorted. */
function idsOf(writes: readonly Write[], change: 'changed' | 'removed'): string[] {
  return writes.flatMap((w) => w.items.filter((i) => i.change === change).map((i) => i.itemId)).sort();
}

function changedItem(writes: readonly Write[], itemId: string) {
  for (const w of writes) for (const i of w.items) if (i.change === 'changed' && i.itemId === itemId) return i;
  return undefined;
}

/** The writes of one source chain: each page from the last page's cursor, and only the last says no more. */
function ensureChained(writes: readonly Write[], from: string | null, message: string): void {
  ensure(writes.length > 0, `${message}: written`);
  let expected = from;
  writes.forEach((w, i) => {
    ensure(w.fromCursor === expected, `${message}: each page follows the one before`);
    ensure(w.more === (i < writes.length - 1), `${message}: only the last page ends the feed`);
    expected = w.cursor;
  });
}

/** Synthetic items in Adele's inbox that m365-mcp is asked about by name. */
function askedAbout(n: number): ItemAt[] {
  return Array.from({ length: n }, (_, i) => ({ grant: ADELE, source: IN_INBOX, itemId: `AAMkAGI2-asked-${String(i).padStart(3, '0')}` }));
}

function outcomes(index: ScriptedIndex): string[] {
  return index.checks().flatMap((c) => c.items.map((i) => i.outcome));
}

export function mcpConformance(): readonly ConformanceCase<McpSide>[] {
  return [
    {
      name: 'sends its policy revision, asks what is due, and sends nothing more when nothing is',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = await step(side, null);
        same(index.ops(), ['policy_revision', 'due'], 'the revision, then the question');
        const [revision, due] = index.sent;
        ensure(revision?.op === 'policy_revision' && due?.op === 'due', 'in that order');
        same(due.request.policyRevision, revision.request.revision, 'due carries the same revision');
        same((await step(side, null)).ops(), ['due'], 'a revision the index already has is not sent again');
      },
    },
    {
      name: 'sends nothing for work without a live grant carrying the same opt-in number',
      async run(side) {
        same((await step(side, work(ADELE))).ops().filter((op) => op !== 'policy_revision'), ['due'], 'no grant');
        await side.harness.grant(ADELE, OPT_IN);
        same((await step(side, work(ADELE, { optInRecord: OPT_IN + 1 }))).ops(), ['due'], 'another opt-in number');
        same((await step(side, work(ADELE, { check: [{ source: IN_INBOX, itemId: ITEMS.lunchPlan }] }))).ops().includes('check_results'), true, 'the same number gets work done');
        await side.harness.endGrant(ADELE);
        same((await step(side, work(ADELE, { check: [{ source: IN_INBOX, itemId: ITEMS.lunchPlan }] }))).ops(), ['due'], 'an ended grant');
      },
    },
    {
      name: 'walks every folder from the start and writes each item once under its own folder, carrying the work back',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = await step(side, work(ADELE));
        const inbox = index.writes(IN_INBOX);
        ensureChained(inbox, null, 'the inbox');
        same(idsOf(inbox, 'changed'), [ITEMS.renewalQuote, ITEMS.lunchPlan, ITEMS.identityNote].sort(), 'the inbox, once each');
        same(idsOf(inbox, 'removed'), [], 'nothing removed on a first walk');
        ensureChained(index.writes(IN_ARCHIVE), null, 'the archive');
        same(idsOf(index.writes(IN_ARCHIVE), 'changed'), [ITEMS.archived], 'another folder is its own feed');
        same(index.writes().length, index.writes(IN_INBOX).length + index.writes(IN_ARCHIVE).length, 'nothing from any other source');
        const due = index.sent.find((s) => s.op === 'due');
        for (const w of index.writes()) {
          same([w.partition, w.epoch, w.optInRecord, w.lease], [ADELE, EPOCH, OPT_IN, LEASE], 'the work it was handed');
          ensure(due?.op === 'due' && w.policyRevision === due.request.policyRevision, 'the revision');
        }
        const quote = changedItem(inbox, ITEMS.renewalQuote);
        ensure(quote !== undefined, 'read');
        same(quote.chunks.map((c) => c.number), [0, 1], 'chunks numbered from zero');
        same(quote.names.subject, 'Fabrikam renewal quote', 'the names for tag matching');
      },
    },
    {
      name: 'follows the stored cursor: an edit is sent as changed with its new text, a deletion as removed',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const walk = await step(side, work(ADELE));
        const stored = walk.cursors();
        await side.harness.editItem(AT.lunchPlan, ['Lunch moved to Thursday.']);
        await side.harness.deleteItem(AT.renewalQuote);
        const first = changedItem(walk.writes(IN_INBOX), ITEMS.lunchPlan);
        const delta = await step(side, work(ADELE, { cursors: stored }));
        const inbox = delta.writes(IN_INBOX);
        ensureChained(inbox, stored.find((c) => key(c.source) === key(IN_INBOX))?.cursor ?? null, 'the inbox');
        same(idsOf(inbox, 'changed'), [ITEMS.lunchPlan], 'the edit');
        same(idsOf(inbox, 'removed'), [ITEMS.renewalQuote], 'the deletion');
        const edited = changedItem(inbox, ITEMS.lunchPlan);
        same(edited?.chunks, [{ number: 0, text: 'Lunch moved to Thursday.' }], 'the new text');
        ensure(edited?.contentVersion !== first?.contentVersion, 'a new content version');
        same(idsOf(delta.writes(IN_ARCHIVE), 'changed'), [], 'nothing in the archive');
        const quiet = await step(side, work(ADELE, { cursors: delta.cursors() }));
        same([...idsOf(quiet.writes(), 'changed'), ...idsOf(quiet.writes(), 'removed')], [], 'nothing after');
      },
    },
    {
      name: 'sends an item newly blocked by its own label as removed, exactly like a deletion, and checks it as removed',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.blockLabel(BLOCKED_LABEL);
        const walk = await step(side, work(ADELE));
        await side.harness.labelItem(AT.identityNote, BLOCKED_LABEL);
        await side.harness.deleteItem(AT.lunchPlan);
        const delta = await step(side, work(ADELE, { cursors: walk.cursors(), check: [{ source: IN_INBOX, itemId: ITEMS.identityNote }] }));
        same(outcomes(delta), ['removed'], 'checked as removed');
        const inbox = delta.writes(IN_INBOX);
        same(idsOf(inbox, 'removed'), [ITEMS.identityNote, ITEMS.lunchPlan].sort(), 'both removed');
        const items = inbox.flatMap((w) => w.items);
        const blocked = items.find((i) => i.itemId === ITEMS.identityNote);
        const deleted = items.find((i) => i.itemId === ITEMS.lunchPlan);
        same(Object.keys(blocked ?? {}).sort(), Object.keys(deleted ?? {}).sort(), 'a block and a deletion look the same');
      },
    },
    {
      name: 'sends a raised revision first and on everything after, walks past what the rule blocks, and checks it as removed',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        const before = await step(side, work(SITE_GRANT, { check: [{ source: IN_DOCUMENTS, itemId: ITEMS.budget }] }));
        same(outcomes(before), ['allowed'], 'allowed first');
        const first = before.sent.find((s) => s.op === 'policy_revision');
        ensure(first?.op === 'policy_revision', 'a revision was sent');
        await side.harness.labelItem(AT.budget, 'Finance');
        await side.harness.blockLabel('Finance');
        const after = await step(side, work(SITE_GRANT, { check: [{ source: IN_DOCUMENTS, itemId: ITEMS.budget }] }));
        const raised = after.sent.at(0);
        ensure(raised?.op === 'policy_revision' && raised.request.revision > first.request.revision, 'the raised revision goes first');
        for (const s of after.sent) {
          if (s.op === 'due' || s.op === 'write' || s.op === 'check_results') ensure(s.request.policyRevision === raised.request.revision, `${s.op} carries it`);
        }
        same(outcomes(after), ['removed'], 'removed now');
        ensure(!idsOf(after.writes(IN_DOCUMENTS), 'changed').includes(ITEMS.budget), 'a blocked item is never sent as changed');
      },
    },
    {
      name: 'still checks a newly blocked item as removed when the feed wrongly reports nothing',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.blockLabel(BLOCKED_LABEL);
        const walk = await step(side, work(ADELE));
        await side.harness.silenceFeed(true);
        await side.harness.labelItem(AT.renewalQuote, BLOCKED_LABEL);
        const delta = await step(side, work(ADELE, { cursors: walk.cursors(), check: [{ source: IN_INBOX, itemId: ITEMS.renewalQuote }] }));
        same(idsOf(delta.writes(), 'removed'), [], 'the feed says nothing');
        same(outcomes(delta), ['removed'], 'the check still refuses it');
      },
    },
    {
      name: 'never sends a passing failure as removed: the check answers try again, and no write drops the item',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.failItemTransiently(AT.lunchPlan);
        const index = await step(side, work(ADELE, { check: [{ source: IN_INBOX, itemId: ITEMS.lunchPlan }] }));
        same(outcomes(index), ['try_again'], 'check');
        ensure(!idsOf(index.writes(), 'removed').includes(ITEMS.lunchPlan), 'never written as removed');
        ensure(!index.writes(IN_INBOX).some((w) => !w.more), 'the folder\'s feed is not ended past it');
      },
    },
    {
      name: 'answers one result per item it was handed, in order, and never confirms an id under a folder or drive it is not in',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const check = [
          { source: IN_ARCHIVE, itemId: ITEMS.renewalQuote },
          { source: IN_ARCHIVE, itemId: ITEMS.archived },
          { source: IN_INBOX, itemId: ITEMS.renewalQuote },
          { source: IN_INBOX, itemId: ITEMS.biancaNote },
          { source: IN_INBOX, itemId: 'no-such-item' },
        ];
        const mail = await step(side, work(ADELE, { check }));
        same(mail.checks().flatMap((c) => c.items.map((i) => ({ source: i.source, itemId: i.itemId }))), check, 'one per item, by the source it was handed');
        same(outcomes(mail), ['removed', 'allowed', 'allowed', 'removed', 'removed'], 'the wrong folder, and outside the grant, are removed');
        const content = mail.checks().flatMap((c) => c.items.flatMap((i) => Object.keys(i))).filter((k) => !['source', 'itemId', 'outcome'].includes(k));
        same(content, [], 'no content in a check');
        ensure(mail.checks().length > 0 && mail.checks().every((c) => c.lease === LEASE && c.epoch === EPOCH), 'each check carries the lease and epoch it was handed');

        await side.harness.grant(SITE_GRANT, OPT_IN);
        const files = await step(side, work(SITE_GRANT, { check: [{ source: IN_RECORDS, itemId: ITEMS.budget }, { source: IN_RECORDS, itemId: ITEMS.retention }] }));
        same(outcomes(files), ['removed', 'allowed'], 'an id only another drive holds is not here');
        await side.harness.deleteItem(AT.retention);
        const after = await step(side, work(SITE_GRANT, { check: [{ source: IN_RECORDS, itemId: ITEMS.retention }, { source: IN_DOCUMENTS, itemId: ITEMS.migrationPlan }] }));
        same(outcomes(after), ['removed', 'allowed'], 'deleted in its drive, and the same id in the other drive stays');
      },
    },
    {
      name: 'writes each file under the drive it is in, when two drives of one site hold the same id, and never under the other',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        ensure(ITEMS.migrationPlan === ITEMS.retention, 'the fixture gives both files one id');
        const walk = await step(side, work(SITE_GRANT));
        const plan = changedItem(walk.writes(IN_DOCUMENTS), ITEMS.migrationPlan);
        const retention = changedItem(walk.writes(IN_RECORDS), ITEMS.retention);
        ensure(plan !== undefined && retention !== undefined, 'each drive writes its own');
        same([plan.chunks.length, retention.chunks.length], [3, 1], 'the plan from the first drive, the schedule from the second');
        ensure(plan.names.title !== retention.names.title, 'two different files');
        same(idsOf(walk.writes(IN_RECORDS), 'changed'), [ITEMS.retention], 'nothing from the first drive under the second');

        await side.harness.deleteItem(AT.retention);
        const delta = await step(side, work(SITE_GRANT, { cursors: walk.cursors() }));
        same(idsOf(delta.writes(IN_RECORDS), 'removed'), [ITEMS.retention], 'the deletion on its own feed');
        same(idsOf(delta.writes(IN_DOCUMENTS), 'removed'), [], 'and nothing on the other');
      },
    },
    {
      name: 'never follows a handle it did not issue for that grant and that folder or drive: another source\'s, another grant\'s, or a URL',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        const walk = await step(side, work(SITE_GRANT));
        const documents = walk.cursors().find((c) => key(c.source) === key(IN_DOCUMENTS));
        ensure(documents !== undefined, 'a handle for the first drive');
        await side.harness.editItem(AT.migrationPlan, ['A shorter migration plan.']);
        const crossed = await step(side, work(SITE_GRANT, { cursors: [{ source: IN_RECORDS, cursor: documents.cursor }] }));
        same(crossed.writes(IN_RECORDS), [], 'nothing is written under the second drive from the first drive\'s handle');

        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.grant(BIANCA, OPT_IN);
        const adele = await step(side, work(ADELE));
        const inbox = adele.cursors().find((c) => key(c.source) === key(IN_INBOX));
        ensure(inbox !== undefined, 'a handle for Adele\'s inbox');
        same((await step(side, work(BIANCA, { cursors: [inbox] }))).writes(IN_INBOX), [], 'another grant\'s handle');
        same((await step(side, work(ADELE, { cursors: [{ source: IN_ARCHIVE, cursor: inbox.cursor }] }))).writes(IN_ARCHIVE), [], 'another folder\'s handle');
        const url = 'https://graph.example.com/v1.0/me/mailFolders/inbox/messages/delta?$deltatoken=abc';
        same((await step(side, work(ADELE, { cursors: [{ source: IN_INBOX, cursor: url }] }))).writes(IN_INBOX), [], 'a URL');
      },
    },
    {
      name: 'walks a folder from the start again when its cursor is dead',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const walk = await step(side, work(ADELE));
        await side.harness.expireCursors();
        const again = await step(side, work(ADELE, { cursors: walk.cursors() }));
        ensureChained(again.writes(IN_INBOX), null, 'from the start');
        same(idsOf(again.writes(IN_INBOX), 'changed').length, 3, 'a full resync');
      },
    },
    {
      name: 'lets a step be repeated within the grace period, and walks from the start after it',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const walk = await step(side, work(ADELE));
        await side.harness.editItem(AT.lunchPlan, ['Lunch is cancelled.']);
        const first = await step(side, work(ADELE, { cursors: walk.cursors() }));
        await step(side, work(ADELE, { cursors: first.cursors() })); // the successor is used
        await side.harness.advanceClock(7 * 86_400);
        const replay = await step(side, work(ADELE, { cursors: walk.cursors() }));
        same(idsOf(replay.writes(IN_INBOX), 'changed'), [ITEMS.lunchPlan], 'the same step again');
        await side.harness.advanceClock(2 * 86_400);
        const late = await step(side, work(ADELE, { cursors: walk.cursors() }));
        ensureChained(late.writes(IN_INBOX), null, 'past the grace period, from the start');
      },
    },
    {
      name: 'sends with each write the tag list its grant\'s holder can open, and a rename keeps the number',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.grant(SITE_GRANT, OPT_IN);
        const index = new ScriptedIndex();
        const asAdele = (await step(side, work(ADELE), index)).writes().at(0)?.tags;
        const asReader = (await step(side, work(SITE_GRANT), index)).writes().at(0)?.tags;
        ensure(asAdele !== undefined && asAdele !== null && asReader !== undefined && asReader !== null, 'a tag list on the writes');
        same(asAdele.entries.map((e) => e.number).sort(), visibleTags(FIXTURE, PEOPLE.adele), 'Adele');
        same(asReader.entries.map((e) => e.number).sort(), visibleTags(FIXTURE, PEOPLE.reader), 'the site grant reads as its reader');
        const tag = FIXTURE.tags?.at(0);
        ensure(tag !== undefined, 'the fixture has tags');
        await side.harness.renameTag(tag.number, 'Fabrikam renewal 2027');
        const writes = (await step(side, work(ADELE), index)).writes();
        const renamed = writes.at(0);
        ensure(renamed?.listUpdate !== undefined && renamed.tags !== null, 'a rename is a new version of the list');
        ensure(renamed.listUpdate.entries.some((e) => e.number === tag.number), 'the number stays on it');
        ensure(renamed.tags.entries.some((e) => e.number === tag.number && e.name === 'Fabrikam renewal 2027'), 'same number, new name');
        ensure(writes.slice(1).every((w) => w.tags !== null && w.tags.version?.number === 2), 'the writes after it carry the version the index gave');
      },
    },
    {
      name: 'ends the grant when the index says the target is stopped, and sends nothing for it after',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = new ScriptedIndex();
        index.refuseWith('write', 'target_stopped');
        await step(side, work(ADELE), index);
        same(index.writes().length, 1, 'no write after the refusal');
        same(await side.harness.hasLiveGrant(ADELE), false, 'the grant ended');
        same((await step(side, work(ADELE))).ops(), ['due'], 'nothing sent after');
      },
    },
    {
      name: 'stops the step when the index says the lease is lost, sends nothing more under it, and keeps the grant',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = new ScriptedIndex();
        index.refuseWith('write', 'lease_lost');
        await step(side, work(ADELE), index);
        same(index.writes().length, 1, 'no write after the refusal');
        same(await side.harness.hasLiveGrant(ADELE), true, 'the grant stays');
        const checked = new ScriptedIndex();
        checked.refuseWith('check_results', 'lease_lost');
        await step(side, work(ADELE, { check: [{ source: IN_INBOX, itemId: ITEMS.lunchPlan }] }), checked);
        same(checked.writes(), [], 'no write after a refused check');
        const next = (await step(side, work(ADELE, { lease: 'lease-4' }))).writes();
        ensure(next.length > 0 && next.every((w) => w.lease === 'lease-4'), 'the next work carries its own lease');
      },
    },
    {
      name: 'answers a list to check longer than a batch in calls of at most 20 under the work\'s lease, each item once, and sends no more of it after a refusal',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const many = Array.from({ length: LIMITS.batchItems * 2 + 5 }, (_, i) => ({ source: IN_INBOX, itemId: `due-${String(i).padStart(2, '0')}` }));
        const checks = (await step(side, work(ADELE, { check: many }))).checks();
        same(checks.length, Math.ceil(many.length / LIMITS.batchItems), 'as few calls as the batches need');
        ensure(checks.every((c) => c.items.length <= LIMITS.batchItems), 'none longer than a batch');
        ensure(checks.every((c) => c.lease === LEASE && c.epoch === EPOCH && c.optInRecord === OPT_IN), 'every one carries the work back');
        same(checks.flatMap((c) => c.items.map((i) => i.itemId)).sort(), many.map((i) => i.itemId), 'every item answered, once');
        const refused = new ScriptedIndex();
        refused.refuseWith('check_results', 'lease_lost');
        await step(side, work(ADELE, { check: many, lease: 'lease-5' }), refused);
        same(refused.checks().length, 1, 'nothing more of the list after the refusal');
        same(refused.writes(), [], 'and no write');
      },
    },
    {
      name: 'drops the work when the index says the epoch changed, and keeps the grant',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = new ScriptedIndex();
        index.refuseWith('check_results', 'epoch_changed');
        await step(side, work(ADELE, { check: [{ source: IN_INBOX, itemId: ITEMS.lunchPlan }] }), index);
        same(index.writes(), [], 'no write after the refusal');
        same(await side.harness.hasLiveGrant(ADELE), true, 'the grant stays');
      },
    },
    {
      name: 'reads the tag list once the work is handed out and sends it, naming no entry, as a list update on the first write, then writes at the version the index gave',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = new ScriptedIndex();
        const writes = (await step(side, work(ADELE), index)).writes();
        const [first, ...rest] = writes;
        ensure(first?.listUpdate !== undefined && first.tags !== null, 'the first write carries the list');
        same([first.listUpdate.replaces, first.tags.version], [null, null], 'replacing none, and no version of its own yet');
        same(first.listUpdate.entries.map((e) => e.number).sort(), (FIXTURE.tags ?? []).map((t) => t.number).sort(), 'every number on the list, whoever can open it');
        const described = JSON.stringify(first.listUpdate);
        ensure((FIXTURE.tags ?? []).every((t) => !described.includes(t.name) && t.otherNames.every((n) => !described.includes(n))), 'no name or other name in the update');
        ensure(rest.length > 0 && rest.every((w) => w.listUpdate === undefined && w.tags !== null && w.tags.version?.number === index.newest?.number && w.tags.version?.digest === index.newest?.digest), 'the rest at the version the index gave');
        ensure((await step(side, work(ADELE), index)).writes().every((w) => w.listUpdate === undefined), 'an unchanged list is not sent again');
        await side.harness.deleteTag(FIXTURE.tags?.at(0)?.number ?? 0);
        const next = (await step(side, work(ADELE), index)).writes().at(0)?.listUpdate;
        ensure(next !== undefined && next.replaces?.number === 1 && next.entries.length === (FIXTURE.tags?.length ?? 0) - 1, 'a deletion is a new version, replacing the last one accepted');
      },
    },
    {
      name: 'after a stale refusal reads the list again and sends it as replacing the newest version the index named, before any other write',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const held = { number: 6, digest: 'digest-held-by-the-index-000' };
        const tag = FIXTURE.tags?.find((t) => t.visibleTo === 'everyone');
        ensure(tag !== undefined, 'the fixture has a tag everyone can open');
        const index = new ScriptedIndex();
        // The list changes after the first write was sent and before its refusal comes back.
        index.stale(1, held, () => side.harness.renameTag(tag.number, 'Renamed at the refusal'));
        const writes = (await step(side, work(ADELE), index)).writes();
        const [refused, again] = writes;
        ensure(refused?.listUpdate !== undefined && again?.listUpdate !== undefined, 'the list, then the list again');
        same(again.listUpdate.replaces, held, 'replacing the newest the index named');
        ensure(again.listUpdate.digest !== refused.listUpdate.digest, 'the list read again, not the one read before the refusal');
        const entry = (w: Write) => w.listUpdate?.entries.find((e) => e.number === tag.number);
        const [before, now] = [entry(refused), entry(again)];
        ensure(before !== undefined && now !== undefined && now.namesDigest !== before.namesDigest, 'the update describes the renamed entry as it reads now');
        ensure(again.tags !== null && again.tags.entries.some((e) => e.number === tag.number && e.name === 'Renamed at the refusal'), 'the page tagged with the list as it is now');
        same([again.source, again.fromCursor, again.cursor], [refused.source, refused.fromCursor, refused.cursor], 'the same page again, and nothing in between');
        const digest = again.listUpdate.digest;
        const restored = new ScriptedIndex();
        restored.stale(1, { number: 9, digest });
        const after = (await step(side, work(ADELE), restored)).writes();
        same(after.at(1)?.listUpdate, undefined, 'when the newest is already this list, no update');
        same(after.at(1)?.tags?.version, { number: 9, digest }, 'it writes at the version the index named');
      },
    },
    {
      name: 'sends no other write while its list update is refused as unavailable, and sends it again on the next work',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = new ScriptedIndex();
        index.refuseWith('write', 'unavailable');
        const refused = await step(side, work(ADELE, { presenceCheck: true }), index);
        same(refused.writes().length, 1, 'nothing after the refused update');
        same(refused.presences(), [], 'no other work either');
        ensure((await step(side, work(ADELE))).writes().at(0)?.listUpdate !== undefined, 'sent again on the next work');
      },
    },
    {
      name: 'sends the text of the library columns named for tags with files, and none with mail',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        await side.harness.grant(ADELE, OPT_IN);
        const files = (await step(side, work(SITE_GRANT))).writes();
        same(changedItem(files, ITEMS.budget)?.columns, ['  Contoso   migration '], 'the column text as read');
        same(changedItem(files, ITEMS.scopeDoc)?.columns, undefined, 'none where the file has none');
        const mail = (await step(side, work(ADELE))).writes().flatMap((w) => w.items);
        ensure(mail.length > 0 && mail.every((i) => !('columns' in i)), 'none on mail');
      },
    },
    {
      name: 'sends an item it can read about but get no text from with its reason, and one policy refuses as removed, never with a reason',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        const walk = await step(side, work(SITE_GRANT));
        await side.harness.withoutText(AT.scopeDoc, 'too_large');
        await side.harness.withoutText(AT.budget, 'no_text');
        await side.harness.labelItem(AT.budget, BLOCKED_LABEL);
        await side.harness.blockLabel(BLOCKED_LABEL);
        const items = (await step(side, work(SITE_GRANT, { cursors: walk.cursors() }))).writes(IN_DOCUMENTS).flatMap((w) => w.items);
        const large = items.find((i) => i.itemId === ITEMS.scopeDoc);
        ensure(large?.change === 'without_text', 'sent without text');
        same([large.reason, 'chunks' in large], ['too_large', false], 'with its reason and no chunks');
        same(items.find((i) => i.itemId === ITEMS.budget), { change: 'removed', itemId: ITEMS.budget }, 'policy refuses it: removed, and nothing else');
      },
    },
    {
      name: 'names every partition whose grant has ended each time it asks what is due',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.grant(SITE_GRANT, OPT_IN);
        same((await step(side, null)).dues().at(0)?.endedGrants, [], 'none ended');
        await side.harness.endGrant(ADELE);
        same((await step(side, null)).dues().at(0)?.endedGrants, [ADELE], 'Adele\'s ended');
        await side.harness.endGrant(SITE_GRANT);
        const both = (await step(side, null)).dues().at(0)?.endedGrants ?? [];
        same([...both].map((p) => JSON.stringify(p)).sort(), [ADELE, SITE_GRANT].map((p) => JSON.stringify(p)).sort(), 'the whole list each time');
        await side.harness.grant(ADELE, OPT_IN + 1);
        same((await step(side, null)).dues().at(0)?.endedGrants, [SITE_GRANT], 'a renewed grant is no longer named');
      },
    },
    {
      name: 'answers a presence check with items changed between an hour and 30 days ago that policy allows, leaving out items without text, under the work it was handed',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.blockLabel(BLOCKED_LABEL);
        const walk = await step(side, work(ADELE));
        same(walk.presences(), [], 'none unless due');
        await side.harness.editItem(AT.lunchPlan, ['Lunch moved to Thursday.']);
        await side.harness.withoutText(AT.identityNote, 'unreadable');
        await side.harness.labelItem(AT.renewalQuote, BLOCKED_LABEL);
        const checked = await step(side, work(ADELE, { cursors: walk.cursors(), presenceCheck: true }));
        const [asked] = checked.presences();
        ensure(asked !== undefined, 'asked which are stored');
        same(asked.items, [{ source: IN_ARCHIVE, itemId: ITEMS.archived }], 'changed under an hour ago, without text, and blocked are all left out');
        same([asked.lease, asked.epoch, asked.optInRecord], [LEASE, EPOCH, OPT_IN], 'under the work');
        await side.harness.advanceClock(2 * 3600);
        const later = (await step(side, work(ADELE, { cursors: checked.cursors(), presenceCheck: true }))).presences().at(0)?.items;
        same(later, [{ source: IN_INBOX, itemId: ITEMS.lunchPlan }], 'the edit once an hour has passed, and the archived note, now changed over 30 days ago, left out');
      },
    },
    {
      name: 'walks pinned work from the start where no cursor is listed and carries on from one that is, with the list kept for its version, and says the list is lost when it can\'t read that version back',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = new ScriptedIndex();
        await step(side, work(ADELE), index);
        const pinned = index.newest;
        ensure(pinned !== null, 'the index took a version');
        const tag = FIXTURE.tags?.at(0);
        ensure(tag !== undefined, 'the fixture has tags');
        await side.harness.renameTag(tag.number, 'Fabrikam renewal 2027');
        const pass = await step(side, work(ADELE, { pinned }), index);
        ensureChained(pass.writes(IN_INBOX), null, 'every source with no cursor listed from the start');
        ensure(pass.writes().every((w) => w.tags !== null && w.tags.version?.number === pinned.number && w.tags.version.digest === pinned.digest), 'every write at the pinned version');
        ensure(pass.writes().every((w) => w.tags?.entries.some((e) => e.number === tag.number && e.name === tag.name)), 'tagged with the list kept for it, not the list now');
        // A pinned walk that outlived its hold is handed out again with the cursor it stored.
        await side.harness.editItem(AT.lunchPlan, ['Lunch moved to Friday.']);
        const stored = pass.cursors();
        const onward = await step(side, work(ADELE, { pinned, cursors: stored }), index);
        ensureChained(onward.writes(IN_INBOX), stored.find((c) => key(c.source) === key(IN_INBOX))?.cursor ?? null, 'carried on from the cursor listed');
        ensure(onward.writes().every((w) => w.tags !== null && w.tags.version?.number === pinned.number && w.tags.version.digest === pinned.digest), 'still at the pinned version');
        await side.harness.restart();
        const lost = await step(side, work(ADELE, { pinned }), index);
        same(lost.writes(), [], 'nothing written without the pinned list');
        const report = lost.sent.find((x) => x.op === 'pinned_list_lost');
        ensure(report?.op === 'pinned_list_lost' && report.request.pinned.number === pinned.number && report.request.lease === LEASE, 'the index is told, under the work');
        const current = index.newest;
        ensure(current !== null && current.number !== pinned.number, 'the index holds the renamed list');
        await side.harness.restart();
        const carried = await step(side, work(ADELE, { pinned: current }), index);
        ensure(carried.writes().length > 0 && !carried.ops().includes('pinned_list_lost'), 'a list read back at the pinned version carries on');
      },
    },
    {
      name: 'sends the whole list of folders or drives it walks, under the work, before its first write, on every work',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        for (const handed of [work(ADELE), work(ADELE, { lease: 'lease-4', cursors: [] }), work(ADELE, { lease: 'lease-5', pinned: null, presenceCheck: true })]) {
          const index = await step(side, handed);
          const ops = index.ops();
          const firstWrite = ops.indexOf('write');
          ensure(firstWrite > 0, 'it wrote');
          ensure(ops.lastIndexOf('sources') >= 0 && ops.lastIndexOf('sources') < firstWrite, 'the list goes before any write');
          ensure(ops.indexOf('sources') > ops.indexOf('due'), 'and after the work is handed out');
          const [list, ...more] = index.lists();
          ensure(list !== undefined && more.length === 0, 'one part');
          same([list.part, list.last, list.overLimit], [0, true, false], 'part 0, the last, not over the limit');
          same(list.sources.map(key).sort(), [IN_INBOX, IN_ARCHIVE].map(key).sort(), 'every folder it walks, each once');
          same([list.partition, list.epoch, list.optInRecord, list.lease], [ADELE, EPOCH, OPT_IN, handed.lease], 'under the work it was handed');
          ensure(index.writes().every((w) => w.policyRevision === list.policyRevision), 'every write under the list\'s revision');
        }
      },
    },
    {
      name: 'sends one empty last part for a partition with nothing to walk, and writes nothing',
      async run(side) {
        await side.harness.grant(EMPTY_SITE, OPT_IN);
        const index = await step(side, work(EMPTY_SITE));
        same(index.lists().map((l) => [l.part, l.last, l.sources]), [[0, true, []]], 'one part, the last, with nothing on it');
        same(index.writes(), [], 'no write');
      },
    },
    {
      name: 'sends a list of 5,001 sources as two parts, in order, before any write',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        await side.harness.addSources(SITE_GRANT, 4_999);
        const index = await step(side, work(SITE_GRANT));
        const lists = index.lists();
        same(lists.map((l) => [l.part, l.last, l.sources.length]), [[0, false, 5_000], [1, true, 1]], 'two parts, numbered from 0, only the second the last');
        const all = lists.flatMap((l) => l.sources.map(key));
        same(new Set(all).size, 5_001, 'each source once');
        ensure(all.includes(key(IN_DOCUMENTS)) && all.includes(key(IN_RECORDS)), 'the drives it had');
        const ops = index.ops();
        ensure(ops.lastIndexOf('sources') < ops.indexOf('write'), 'both before any write');
        ensure(index.writes().every((w) => all.includes(key(w.source))), 'every write is for a source on the list');
      },
    },
    {
      name: 'sends nothing more under the work when its list is refused, late or over the limit, and ends the grant only when the target is stopped',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        for (const code of ['lease_lost', 'epoch_changed', 'invalid_request', 'source_list_late', 'source_list_over_limit'] as const) {
          const index = new ScriptedIndex();
          index.refuseWith('sources', code);
          await step(side, work(ADELE, { check: [{ source: IN_INBOX, itemId: ITEMS.lunchPlan }], presenceCheck: true }), index);
          same(index.ops().filter((op) => op !== 'policy_revision'), ['due', 'sources'], `nothing after ${code}`);
          same(await side.harness.hasLiveGrant(ADELE), true, `the grant stays after ${code}`);
        }
        const stopped = new ScriptedIndex();
        stopped.refuseWith('sources', 'target_stopped');
        await step(side, work(ADELE), stopped);
        same(stopped.writes(), [], 'no write');
        same(await side.harness.hasLiveGrant(ADELE), false, 'the grant ended');
      },
    },
    {
      name: 'sends a list of exactly 50,000 sources as 10 parts, and for 50,001 sends only the over-limit marker, writes nothing and keeps the grant',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        await side.harness.addSources(SITE_GRANT, 49_998);
        const full = new ScriptedIndex();
        // One write is enough to see the list went first; refusing it keeps the step from walking 50,000 drives.
        full.refuseWith('write', 'lease_lost');
        await step(side, work(SITE_GRANT), full);
        const parts = full.lists();
        same(parts.map((l) => [l.part, l.last, l.overLimit, l.sources.length]), Array.from({ length: 10 }, (_, i) => [i, i === 9, false, 5_000]), '10 full parts, numbered from 0, only the tenth the last');
        same(new Set(parts.flatMap((l) => l.sources.map(key))).size, 50_000, 'each source once');
        ensure(full.ops().lastIndexOf('sources') < full.ops().indexOf('write'), 'all before the first write');
        await side.harness.addSources(SITE_GRANT, 1);
        const over = new ScriptedIndex();
        over.refuseWith('sources', 'source_list_over_limit');
        await step(side, work(SITE_GRANT, { check: [{ source: IN_DOCUMENTS, itemId: ITEMS.migrationPlan }], presenceCheck: true }), over);
        same(over.lists().map((l) => [l.part, l.last, l.overLimit, l.sources]), [[0, true, true, []]], 'one part: part 0, the last, over the limit, with no sources');
        same(over.ops().filter((op) => op !== 'policy_revision'), ['due', 'sources'], 'nothing after it');
        same(await side.harness.hasLiveGrant(SITE_GRANT), true, 'the grant stays');
      },
    },
    {
      name: 'sends a part refused as unavailable again at once, the same part, and carries on once it is taken; a second unavailable ends the work and keeps the grant',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const once = new ScriptedIndex();
        once.refuseNext('sources', 'unavailable', 1);
        await step(side, work(ADELE), once);
        const [sent, resent, ...more] = once.lists();
        ensure(sent !== undefined && resent !== undefined && more.length === 0, 'the part, then once more');
        same(resent, sent, 'the same part, unchanged');
        same(once.ops().slice(once.ops().indexOf('sources'), once.ops().indexOf('sources') + 2), ['sources', 'sources'], 'at once, with nothing between');
        ensure(once.writes().length > 0, 'and the work carries on');
        const twice = new ScriptedIndex();
        twice.refuseNext('sources', 'unavailable', 2);
        await step(side, work(ADELE, { lease: 'lease-4' }), twice);
        same(twice.ops().filter((op) => op !== 'policy_revision'), ['due', 'sources', 'sources'], 'nothing after a second unavailable');
        same(await side.harness.hasLiveGrant(ADELE), true, 'the grant stays');
      },
    },
    {
      name: 'reads the newest record number from status when it shows the opt-in screen and sends that number when the person agrees, however the record has grown since; after a refusal for good it sends nothing until the screen is shown again, which reads the number again',
      async run(side) {
        const index = new ScriptedIndex();
        index.newestRecord = 7;
        const person = { kind: 'person', person: PEOPLE.adele } as const;
        const screen = await side.showOptIn(index.call, person, ADELE, 'opt_in');
        same(index.ops(), ['status'], 'status when the screen is shown, and nothing else');
        same(index.statuses().map((r) => r.viewer), [person], 'as the person looking');
        // A stop added after the screen was shown, whose number the console never learns:
        // one the index wrote for a partition 14 days without a sync, say.
        index.newestRecord = 9;
        index.refuseNext('opt_in', 'stopped_since_seen', 1);
        index.clear();
        await screen.agree();
        same(index.ops(), ['opt_in'], 'the opt-in, with no second read of status');
        const [refused] = index.optIns();
        ensure(refused !== undefined, 'an opt-in');
        same([refused.seenRecord, refused.kind, refused.target], [7, 'opt_in', ADELE], 'the number read when the screen was shown, never a newer one');
        index.clear();
        await screen.agree();
        same(index.ops(), [], 'nothing more for a screen refused for good');
        same(await side.harness.hasLiveGrant(ADELE), false, 'and no grant');

        index.refuseNext('opt_in', 'unavailable', 1);
        const again = await side.showOptIn(index.call, person, ADELE, 'opt_in');
        await again.agree();
        await again.agree();
        same(index.ops(), ['status', 'opt_in', 'opt_in'], 'shown again, it reads the number again; a passing refusal is sent again');
        const [sent, resent] = index.optIns();
        ensure(sent !== undefined && resent !== undefined, 'two opt-ins');
        same(sent.seenRecord, 9, 'the newest number when the screen was shown again');
        ensure(sent.requestId !== refused.requestId, 'a new agreement is a new request');
        same(resent, sent, 'sent again after a passing refusal, it is the same request');
        same(await side.harness.hasLiveGrant(ADELE), true, 'the accepted opt-in is a grant');

        index.clear();
        const admin = { kind: 'administrator', id: 'admin-console' } as const;
        const siteScreen = await side.showOptIn(index.call, admin, SITE_GRANT, 'site_added');
        await siteScreen.agree();
        same(index.ops(), ['status', 'opt_in'], 'an administrator adding a site, the same way');
        same(index.statuses().map((r) => r.viewer), [admin], 'status as the administrator looking');
        same(index.optIns().map((r) => [r.seenRecord, r.kind, r.target]), [[10, 'site_added', SITE_GRANT]], 'the newest number, which the accepted opt-in moved on');
      },
    },
    {
      name: 'marks the items another system asked about with check_now, by source and id, one partition a call and at most 200 items a call, only where it holds a live grant, and sends nothing else',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        await side.harness.grant(SITE_GRANT, OPT_IN);
        const index = new ScriptedIndex();
        const adele = [AT.lunchPlan, ...askedAbout(LIMITS.checkNowItems + 4)];
        await side.checkNow(index.call, { kind: 'items', items: [...adele, AT.budget, AT.retention, AT.biancaNote, AT.lunchPlan] });
        same([...new Set(index.ops())], ['check_now'], 'only check_now');
        const calls = index.checkNows();
        ensure(calls.every((c) => c.items !== null && c.items.length >= 1 && c.items.length <= LIMITS.checkNowItems), 'at most a call\'s worth each');
        ensure(!calls.some((c) => JSON.stringify(c.partition) === JSON.stringify(BIANCA)), 'nothing for a mailbox without a grant');
        const named = (ref: PartitionRef) => calls.filter((c) => JSON.stringify(c.partition) === JSON.stringify(ref)).flatMap((c) => c.items ?? []).map((i) => `${key(i.source)}|${i.itemId}`).sort();
        same(named(ADELE), adele.map((a) => `${key(a.source)}|${a.itemId}`).sort(), 'every item asked about in the mailbox, once each, under its folder');
        same(calls.filter((c) => JSON.stringify(c.partition) === JSON.stringify(ADELE)).length, 2, 'split across two calls');
        same(named(SITE_GRANT), [`${key(IN_DOCUMENTS)}|${ITEMS.budget}`, `${key(IN_RECORDS)}|${ITEMS.retention}`].sort(), 'each file under its own drive');
      },
    },
    {
      name: 'marks a whole mailbox or site with one check_now naming no items, nothing for one without a live grant, and checks what due hands out as for any check',
      async run(side) {
        await side.harness.grant(SITE_GRANT, OPT_IN);
        const index = new ScriptedIndex();
        await side.checkNow(index.call, { kind: 'partition', partition: SITE_GRANT });
        await side.checkNow(index.call, { kind: 'partition', partition: ADELE });
        same(index.checkNows().map((c) => [c.partition, c.items]), [[SITE_GRANT, null]], 'one call, for the site only, naming no items');
        await side.harness.labelItem(AT.budget, 'Finance');
        await side.harness.blockLabel('Finance');
        const checked = await step(side, work(SITE_GRANT, { check: [{ source: IN_DOCUMENTS, itemId: ITEMS.budget }, { source: IN_DOCUMENTS, itemId: ITEMS.scopeDoc }] }));
        same(outcomes(checked), ['removed', 'allowed'], 'the blocked file is removed by its check result, and only that way');
        ensure(!checked.ops().some((op) => op === 'forget' || op === 'stop' || op === 'clear'), 'nothing else removes it');
      },
    },
    {
      name: 'sends a check_now refused as try again again, the same request, in the next sync step before it asks what is due, and drops one refused for good',
      async run(side) {
        await side.harness.grant(ADELE, OPT_IN);
        const index = new ScriptedIndex();
        index.refuseNext('check_now', 'unavailable', 1);
        await side.checkNow(index.call, { kind: 'items', items: [AT.lunchPlan] });
        const first = index.checkNows();
        same(first.length, 1, 'sent once');
        await step(side, null, index);
        const ops = index.ops();
        ensure(ops.includes('check_now') && ops.indexOf('check_now') < ops.indexOf('due'), 'sent again before due');
        same(index.checkNows(), first, 'the same request');
        same((await step(side, null, index)).ops().filter((op) => op === 'check_now'), [], 'not again once taken');
        index.refuseNext('check_now', 'invalid_request', 1);
        await side.checkNow(index.call, { kind: 'items', items: [AT.identityNote] });
        same((await step(side, null, index)).ops().filter((op) => op === 'check_now'), [], 'a refusal for good is dropped');
      },
    },
  ];
}

function visibleTags(fixture: Fixture, person: string): number[] {
  return (fixture.tags ?? []).filter((t) => t.visibleTo === 'everyone' || t.visibleTo.includes(person)).map((t) => t.number).sort();
}