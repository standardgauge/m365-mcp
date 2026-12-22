// Conformance tests for the index, which answers every call in the contract:
// find, forget, opt_in, stop, clear, clear_status, status, subject_runs,
// approve_subject_run, due, sources, write, check_results, presence,
// pinned_list_lost, policy_revision and check_now. A real index passes these with a
// harness over its test database; the fake passes them with its own. Content
// goes in only the way m365-mcp sends it: due, the work's list of sources,
// then write.

import {
  HEALTH_SIGNALS,
  INDEX_OPERATIONS,
  isRefusal,
  type Operation,
  type Refusal,
  type IndexResult,
  LIMITS,
  type IndexOp,
  type OptInRequest,
  type PartitionRef,
  type Source,
  type TagVersion,
  type Target,
  type WriteRequest,
} from '../schema';
import { CONTRACT_VERSION } from '../version';
import { ask, ensure, expectRefusal, expectResult, same, type ConformanceCase } from './assert';
import { ARCHIVE, DOCUMENTS, INBOX, ITEMS, OTHER_SITE, PEOPLE, RECORDS, SITE } from './fixture';
import type { IndexSide } from './sides';

const V = CONTRACT_VERSION;
const ADELE: PartitionRef = { kind: 'mailbox', owner: PEOPLE.adele };
const BIANCA: PartitionRef = { kind: 'mailbox', owner: PEOPLE.bianca };
const SITE_P: PartitionRef = { kind: 'site', site: SITE };
const FIRM: Target = { kind: 'firm' };
const ADMIN = { kind: 'administrator', id: 'admin-console' } as const;
const FABRIKAM_TAG = 4_210_337;
const IN_INBOX: Source = { kind: 'mail_folder', folderId: INBOX };
const IN_ARCHIVE: Source = { kind: 'mail_folder', folderId: ARCHIVE };
const IN_DOCUMENTS: Source = { kind: 'drive', driveId: DOCUMENTS };
const IN_RECORDS: Source = { kind: 'drive', driveId: RECORDS };
const HOUR = 3600;
const HOUR_MS = HOUR * 1000;

const CONTOSO_TAG = 7_310_021;
const NORTHWIND_TAG = 5_550_102;
const DAY = 86_400;

type ListEntry = NonNullable<WriteRequest['tags']>['entries'][number];
const FABRIKAM_ENTRY: ListEntry = { number: FABRIKAM_TAG, name: 'Fabrikam renewal', otherNames: ['Fabrikam'], type: 'deal', description: 'The Fabrikam renewal.' };
const CONTOSO_ENTRY: ListEntry = { number: CONTOSO_TAG, name: 'Contoso migration', otherNames: ['Contoso'], type: 'client', description: 'Contoso work.' };
const NORTHWIND_SUBJECT: ListEntry = { number: NORTHWIND_TAG, name: 'Northwind Traders', otherNames: [], type: 'subject', description: 'Work for Northwind.' };

/** A list as m365-mcp describes it in a list update. The digests are synthetic: the index only compares them. */
interface List {
  readonly digest: string;
  readonly entries: readonly ListEntry[];
}

function listOf(name: string, entries: readonly ListEntry[]): List {
  return { digest: `digest-of-list-${name}-0000`, entries };
}

function describe(list: List, replaces: TagVersion | null): NonNullable<WriteRequest['listUpdate']> {
  return { digest: list.digest, replaces, entries: list.entries.map((e) => ({ number: e.number, type: e.type, namesDigest: `digest-of-names-${e.number}-${e.name.length}` })) };
}

/** The list m365-mcp sends with every write. Items naming an entry get its number. */
const LIST = listOf('fabrikam', [FABRIKAM_ENTRY]);

/** The newest tag list version each side has accepted, as m365-mcp would remember it. */
const accepted = new WeakMap<IndexSide, TagVersion>();

interface SeedItem {
  readonly itemId: string;
  readonly itemDate: string;
  readonly subject: string;
  readonly chunks: readonly string[];
}

const ADELE_ITEMS: SeedItem[] = [
  { itemId: ITEMS.renewalQuote, itemDate: '2026-11-03T09:00:00Z', subject: 'Fabrikam renewal quote', chunks: ['renewal quote for Fabrikam', 'pricing holds until March'] },
  { itemId: ITEMS.lunchPlan, itemDate: '2026-11-05T09:00:00Z', subject: 'Lunch on Friday', chunks: ['Northwind Traders lunch on Friday'] },
  { itemId: ITEMS.identityNote, itemDate: '2026-11-07T09:00:00Z', subject: 'MFA rollout', chunks: ['MFA rollout for Fabrikam', 'Conditional Access policies'] },
];
const BIANCA_ITEMS: SeedItem[] = [{ itemId: ITEMS.biancaNote, itemDate: '2026-11-04T09:00:00Z', subject: 'Contoso scope', chunks: ['Contoso scope and renewal quote'] }];
const SITE_ITEMS: SeedItem[] = [
  { itemId: ITEMS.migrationPlan, itemDate: '2026-10-02T12:00:00Z', subject: 'Migration plan.docx', chunks: ['mailbox migration plan for Contoso', 'cutover over a weekend'] },
  { itemId: ITEMS.scopeDoc, itemDate: '2026-10-09T12:00:00Z', subject: 'Signed scope.pdf', chunks: ['signed scope for Fabrikam identity work'] },
];
const RETENTION: SeedItem = { itemId: ITEMS.retention, itemDate: '2026-10-20T12:00:00Z', subject: 'Retention schedule.docx', chunks: ['retention schedule for Contoso records'] };
/** Chunks each target holds once populated, as `vectors` counts them. */
const ROWS = { adele: 5, bianca: 1, site: 3 };

type Work = NonNullable<IndexResult<'due'>['work']>;

let requestCounter = 0;
function requestId(): string {
  requestCounter += 1;
  return `conformance-${requestCounter}-${Math.random().toString(36).slice(2, 10)}`;
}

function call<O extends IndexOp>(side: IndexSide, op: O, request: unknown): Promise<IndexResult<O> | Refusal> {
  // eslint-disable-next-line security/detect-object-injection -- op is typed to the table's own keys
  return ask(side.call, op, INDEX_OPERATIONS[op] as Operation<unknown, IndexResult<O>>, request);
}

async function optIn(side: IndexSide, target: PartitionRef, seenRecord: number, kind: OptInRequest['kind'] = 'opt_in', id = requestId()) {
  return call(side, 'opt_in', { contract: V, requestId: id, kind, target, seenRecord, requestedBy: { kind: 'person', id: 'console' } });
}

function samePartition(a: PartitionRef, b: PartitionRef): boolean {
  return JSON.stringify(a) === JSON.stringify(b);
}

/** The sources the cases write under, which every work's list names unless a case says otherwise. */
function defaultSources(partition: PartitionRef): Source[] {
  return partition.kind === 'mailbox' ? [IN_INBOX, IN_ARCHIVE] : [IN_DOCUMENTS, IN_RECORDS];
}

/**
 * Asks what is due until nothing is, and returns each partition's work. Each
 * work's whole list of sources is sent as m365-mcp sends it, unless `lists`
 * is false.
 */
async function takeAll(side: IndexSide, policyRevision = 1, endedGrants: readonly PartitionRef[] = [], lists = true): Promise<Work[]> {
  const works: Work[] = [];
  for (let i = 0; i < 20; i += 1) {
    const answer = expectResult(await call(side, 'due', { contract: V, policyRevision, endedGrants }), 'due');
    if (answer.work === null) return works;
    ensure(!works.some((w) => samePartition(w.partition, answer.work?.partition ?? w.partition)), 'a held partition is not handed out twice');
    works.push(answer.work);
    if (lists) expectResult(await sendList(side, answer.work, defaultSources(answer.work.partition), policyRevision), 'the work\'s list of sources');
  }
  throw new Error('due never ran out of work');
}

interface PartOptions {
  readonly last?: boolean;
  readonly overLimit?: boolean;
  readonly policyRevision?: number;
  readonly lease?: string;
}

/** Sends one part of a source list under the work, and checks the answer carries first-pass state on the last part and only there. */
async function sendPart(side: IndexSide, work: Work, part: number, sources: readonly Source[], options: PartOptions = {}) {
  const last = options.last ?? true;
  const request = { contract: V, partition: work.partition, epoch: work.epoch, optInRecord: work.optInRecord, lease: options.lease ?? work.lease, policyRevision: options.policyRevision ?? 1, part, last, overLimit: options.overLimit ?? false, sources };
  const answer = await call(side, 'sources', request);
  if (!isRefusal(answer)) {
    same(answer.part, part, 'the answer names the part taken');
    ensure((answer.firstPass !== undefined) === last, 'first-pass state on the last part, and only there');
  }
  return answer;
}

/** Sends a whole list in as many parts as it takes, and returns the last part's answer. */
async function sendList(side: IndexSide, work: Work, sources: readonly Source[], policyRevision = 1) {
  const parts = Math.max(1, Math.ceil(sources.length / LIMITS.sourcesPerPart));
  for (let part = 0; part < parts - 1; part += 1) {
    expectResult(await sendPart(side, work, part, sources.slice(part * LIMITS.sourcesPerPart, (part + 1) * LIMITS.sourcesPerPart), { last: false, policyRevision }), 'a part of the list');
  }
  return sendPart(side, work, parts - 1, sources.slice((parts - 1) * LIMITS.sourcesPerPart), { policyRevision });
}

/** Seconds on the side's clock since `from`, a time it gave. */
async function secondsSince(side: IndexSide, from: string): Promise<number> {
  return (Date.parse(await side.harness.now()) - Date.parse(from)) / 1000;
}

/** The first-pass state status reports for the partition to an administrator. */
async function firstPass(side: IndexSide, partition: PartitionRef): Promise<string | undefined> {
  const answer = expectResult(await call(side, 'status', { contract: V, viewer: { kind: 'administrator', id: 'admin-console' } }), 'status');
  return answer.partitions.find((p) => samePartition(p.partition, partition))?.firstPass;
}

/** Opts the site in and hands its work out with no list sent yet. */
async function siteWork(side: IndexSide): Promise<Work> {
  expectResult(await optIn(side, SITE_P, 0, 'site_added'), 'add the site');
  return workFor(await takeAll(side, 1, [], false), SITE_P);
}

/** The next work for the site, after its hold ends, with no list sent yet. */
async function nextSiteWork(side: IndexSide): Promise<Work> {
  await side.harness.advanceClock(LIMITS.holdSeconds);
  return workFor(await takeAll(side, 1, [], false), SITE_P);
}

/** A walk of one source from the start: one page, or two when `open` leaves it unfinished after the first. */
function walk(side: IndexSide, work: Work, source: Source, options: { more?: boolean; fromCursor?: string | null; policyRevision?: number } = {}) {
  return write(side, work, source, [], { items: [], fromCursor: options.fromCursor ?? null, more: options.more ?? false, cursor: `handle-${requestId()}`, ...(options.policyRevision === undefined ? {} : { policyRevision: options.policyRevision }) });
}

const IN_OTHER_DRIVE: Source = { kind: 'drive', driveId: 'drive-other' };

function bulkDrives(n: number): Source[] {
  return Array.from({ length: n }, (_, i) => ({ kind: 'drive', driveId: `drive-bulk-${i}` }) as const);
}

function workFor(works: readonly Work[], partition: PartitionRef): Work {
  const work = works.find((w) => samePartition(w.partition, partition));
  ensure(work !== undefined, 'the partition was handed out');
  return work;
}

function changed(item: SeedItem) {
  return { change: 'changed', itemId: item.itemId, contentVersion: 'v1', itemDate: item.itemDate, names: { subject: item.subject }, chunks: item.chunks.map((text, number) => ({ number, text })) };
}

interface WriteOptions {
  readonly fromCursor?: string | null;
  readonly cursor?: string;
  readonly more?: boolean;
  readonly items?: readonly unknown[];
  readonly policyRevision?: number;
  /** The list to tag with. LIST unless named. */
  readonly list?: List;
  /** The version the write carries, in place of the one m365-mcp would send. */
  readonly version?: TagVersion | null;
  /** A list update to send, in place of the one m365-mcp would send. */
  readonly update?: NonNullable<WriteRequest['listUpdate']> | null;
}

/**
 * A write as m365-mcp sends it: at the version the work is pinned to, or the
 * newest the index accepted, or with a list update when it has accepted none.
 */
function writeRequest(side: IndexSide, work: Work, source: Source, items: readonly SeedItem[], options: WriteOptions = {}) {
  const list = options.list ?? LIST;
  const known = accepted.get(side) ?? null;
  const update = options.update !== undefined ? options.update : known === null ? describe(list, null) : null;
  const version = options.version !== undefined ? options.version : work.pinned ?? (update === null ? known : null);
  return {
    contract: V,
    partition: work.partition,
    epoch: work.epoch,
    optInRecord: work.optInRecord,
    lease: work.lease,
    policyRevision: options.policyRevision ?? 1,
    source,
    fromCursor: options.fromCursor === undefined ? null : options.fromCursor,
    cursor: options.cursor ?? `handle-${requestId()}`,
    more: options.more ?? false,
    tags: { version, entries: list.entries },
    items: options.items ?? items.map(changed),
    ...(update === null ? {} : { listUpdate: update }),
  };
}

async function write(side: IndexSide, work: Work, source: Source, items: readonly SeedItem[], options: WriteOptions = {}) {
  const answer = await call(side, 'write', writeRequest(side, work, source, items, options));
  if (!isRefusal(answer) && answer.tagList !== undefined) accepted.set(side, answer.tagList);
  return answer;
}

function checkResults(side: IndexSide, work: Work, items: readonly { source: Source; itemId: string; outcome: string }[], confirmedAt: string) {
  return call(side, 'check_results', { contract: V, partition: work.partition, epoch: work.epoch, optInRecord: work.optInRecord, lease: work.lease, policyRevision: 1, confirmedAt, items });
}

/** Opts in Adele, Bianca and the site, and writes their items the way one sync pass would. */
async function populate(side: IndexSide) {
  const a = expectResult(await optIn(side, ADELE, 0), 'opt in Adele');
  const b = expectResult(await optIn(side, BIANCA, a.record), 'opt in Bianca');
  const s = expectResult(await optIn(side, SITE_P, b.record, 'site_added'), 'add the site');
  const works = await takeAll(side);
  same(works.length, 3, 'each partition handed out once');
  const adele = workFor(works, ADELE);
  const bianca = workFor(works, BIANCA);
  const site = workFor(works, SITE_P);
  expectResult(await write(side, adele, IN_INBOX, ADELE_ITEMS), 'write Adele');
  expectResult(await write(side, bianca, IN_INBOX, BIANCA_ITEMS), 'write Bianca');
  expectResult(await write(side, site, IN_DOCUMENTS, SITE_ITEMS), 'write the site');
  const synced = await side.harness.now();
  return { adele: a.record, bianca: b.record, site: s.record, latest: s.record, work: { adele, bianca, site }, synced };
}

function find(side: IndexSide, partitions: PartitionRef[], extra: Record<string, unknown> = {}, question = 'Fabrikam renewal quote') {
  return call(side, 'find', { contract: V, person: PEOPLE.adele, question, partitions, ...extra });
}

function status(side: IndexSide, viewer: unknown) {
  return call(side, 'status', { contract: V, viewer });
}

const ADMIN_VIEW = { kind: 'administrator', id: 'admin-console' } as const;

function signalStates(answer: IndexResult<'status'>): Record<string, string> {
  return Object.fromEntries((answer.signals ?? []).map((x) => [x.signal, x.state]));
}

function signalFor(answer: IndexResult<'status'>, signal: string): { state: string; at: string | null } {
  const found = (answer.signals ?? []).find((x) => x.signal === signal);
  ensure(found !== undefined, `the ${signal} signal`);
  return { state: found.state, at: found.at };
}

function reportFor(answer: IndexResult<'status'>, partition: PartitionRef) {
  return answer.partitions.find((p) => samePartition(p.partition, partition));
}

function checkNow(side: IndexSide, partition: unknown, items: readonly { source: Source; itemId: string }[] | null) {
  return call(side, 'check_now', { contract: V, partition, items });
}

/** Asks what is due once, sends that work's list, and returns the work. */
async function dueOnce(side: IndexSide): Promise<Work> {
  const answer = expectResult(await call(side, 'due', { contract: V, policyRevision: 1, endedGrants: [] }), 'due');
  ensure(answer.work !== null, 'work was handed out');
  expectResult(await sendList(side, answer.work, defaultSources(answer.work.partition)), 'the work\'s list of sources');
  return answer.work;
}

function presence(side: IndexSide, work: Work, items: readonly { source: Source; itemId: string }[]) {
  return call(side, 'presence', { contract: V, partition: work.partition, epoch: work.epoch, optInRecord: work.optInRecord, lease: work.lease, policyRevision: 1, items });
}

/** The newest version m365-mcp knows the side holds. */
function known(side: IndexSide): TagVersion {
  const v = accepted.get(side);
  ensure(v !== undefined, 'the index accepted a tag list');
  return v;
}

/** Sends a new list on the work's next write and returns the version it came to. */
async function newList(side: IndexSide, work: Work, source: Source, list: List): Promise<TagVersion> {
  const answer = expectResult(await write(side, work, source, [], { list, update: describe(list, known(side)), items: [], cursor: `handle-${requestId()}`, fromCursor: 'handle-list', more: true }), 'a list update');
  ensure(answer.tagList !== undefined, 'the update came to a version');
  return answer.tagList;
}

/** Whether find, filtering on `tag`, marks the item as carrying it. */
async function carries(side: IndexSide, partition: PartitionRef, tag: number, itemId: string, question: string): Promise<boolean> {
  const answer = expectResult(await call(side, 'find', { contract: V, person: PEOPLE.adele, question, partitions: [partition], filterTags: [tag] }), 'find');
  return answer.candidates.some((c) => c.itemId === itemId && c.tagMatch === true);
}

function sites(n: number): PartitionRef[] {
  return Array.from({ length: n }, (_, i) => ({ kind: 'site', site: `contoso.example.com,site-${i}` }) as const);
}

export function indexConformance(): readonly ConformanceCase<IndexSide>[] {
  return [
    {
      name: 'refuses a request from another major version, and one that does not fit the schema',
      async run(side) {
        expectRefusal(await call(side, 'find', { contract: '9.0.0', person: PEOPLE.adele, question: 'q', partitions: [ADELE] }), 'version_unsupported', 'another major');
        expectRefusal(await call(side, 'due', { contract: '7.1.0', policyRevision: 1, endedGrants: [] }), 'version_unsupported', 'the major before');
        expectRefusal(await call(side, 'find', { contract: V, person: PEOPLE.adele, question: 'q', partitions: [ADELE], debug: true }), 'invalid_request', 'an unknown field');
        expectRefusal(await call(side, 'find', { contract: V, person: 'Adele', question: 'q', partitions: [ADELE] }), 'invalid_request', 'a person who is not an object id');
        expectResult(await call(side, 'find', { contract: '8.999.0', person: PEOPLE.adele, question: 'q', partitions: [ADELE] }), 'a later minor of its own major');
      },
    },
    {
      name: 'returns an opt-in its own record number, and the same answer for the same request id',
      async run(side) {
        const id = requestId();
        const first = expectResult(await optIn(side, ADELE, 0, 'opt_in', id), 'opt in');
        const again = expectResult(await optIn(side, ADELE, 0, 'opt_in', id), 'the retry');
        same(again, first, 'a retry is the same request');
        const renewal = expectResult(await optIn(side, ADELE, first.record, 'renewal'), 'renewal');
        ensure(renewal.record > first.record, 'a new request gets a later place');
        expectRefusal(await optIn(side, ADELE, renewal.record + 5), 'invalid_request', 'a record number nobody could have seen');
        expectRefusal(await optIn(side, ADELE, renewal.record, 'site_added'), 'invalid_request', 'site_added for a mailbox');
      },
    },
    {
      name: 'refuses for good an opt-in made before a stop that covers it, and accepts one made after',
      async run(side) {
        const seen = (await populate(side)).latest;
        const stop = expectResult(await call(side, 'stop', { contract: V, requestId: requestId(), target: ADELE, requestedBy: ADMIN }), 'stop');
        ensure(stop.record !== null, 'the stop has a number');
        const id = requestId();
        const late = expectRefusal(await optIn(side, ADELE, seen, 'opt_in', id), 'stopped_since_seen', 'agreed before the stop');
        ensure(late.refusal.kind === 'refused', 'for good');
        expectRefusal(await optIn(side, ADELE, stop.record, 'opt_in', id), 'stopped_since_seen', 'the retry gets the first answer');
        expectResult(await optIn(side, ADELE, stop.record), 'agreed after seeing the stop');
        expectResult(await optIn(side, BIANCA, seen, 'renewal'), 'a stop for Adele does not cover Bianca');
      },
    },
    {
      name: 'a whole-firm stop covers every mailbox and site, and empties them all',
      async run(side) {
        const seen = (await populate(side)).latest;
        same(await side.harness.vectors(FIRM), ROWS.adele + ROWS.bianca + ROWS.site, 'every chunk held');
        const before = await side.harness.count(FIRM);
        const stop = expectResult(await call(side, 'stop', { contract: V, requestId: requestId(), target: FIRM, requestedBy: ADMIN }), 'firm stop');
        ensure(stop.state === 'done' || stop.state === 'in_progress', 'started');
        ensure(stop.countBefore === before, 'counted every row');
        expectRefusal(await optIn(side, BIANCA, seen, 'renewal'), 'stopped_since_seen', 'Bianca');
        expectRefusal(await optIn(side, SITE_P, seen, 'site_added'), 'stopped_since_seen', 'the site');
        ensure((await side.harness.count(FIRM)) === 0, 'nothing left');
      },
    },
    {
      name: 'answers status, for every viewer, with the newest record number whoever added the entry, and takes an opt-in carrying it after a stop whose number the console never saw',
      async run(side) {
        const person = { kind: 'person', person: PEOPLE.adele } as const;
        const newest = async (viewer: unknown) => expectResult(await status(side, viewer), 'status').newestRecord;
        same(await newest(person), 0, 'an empty record');
        const records = await populate(side);
        same([await newest(person), await newest(ADMIN_VIEW)], [records.latest, records.latest], 'the newest entry, the same for a person and an administrator');
        // The console never learns this stop's number: an administrator's, or one the index adds itself.
        const stop = expectResult(await call(side, 'stop', { contract: V, requestId: requestId(), target: ADELE, requestedBy: ADMIN }), 'stop');
        ensure(stop.record !== null, 'the stop has a number');
        expectRefusal(await optIn(side, ADELE, records.latest), 'stopped_since_seen', 'a screen shown before the stop');
        const seen = await newest(person);
        ensure(seen >= stop.record, 'status answers a number at or past the stop');
        const back = expectResult(await optIn(side, ADELE, seen), 'a screen shown after the stop');
        same(await newest(person), back.record, 'the opt-in is the newest entry now');
        const rebuild = expectResult(await call(side, 'clear', { contract: V, requestId: requestId(), target: SITE_P, requestedBy: ADMIN }), 'rebuild');
        const cleared = expectResult(await call(side, 'clear_status', { contract: V, clearId: rebuild.clearId }), 'the rebuild\'s state');
        ensure(cleared.record !== null, 'the rebuild has a number');
        same(await newest(ADMIN_VIEW), cleared.record, 'a rebuild is an entry too');
      },
    },
    {
      name: 'searches only the partitions it is given, and only the asker\'s own mailbox',
      async run(side) {
        await populate(side);
        const answer = expectResult(await find(side, [ADELE]), 'find');
        ensure(answer.candidates.length > 0, 'something found');
        ensure(answer.candidates.every((c) => c.partition.kind === 'mailbox' && c.partition.owner === PEOPLE.adele), 'only Adele\'s mailbox');
        const adeleIds = new Set(ADELE_ITEMS.map((i) => i.itemId));
        ensure(answer.candidates.every((c) => adeleIds.has(c.itemId)), 'only items written there');
        expectRefusal(await find(side, [ADELE, BIANCA]), 'foreign_mailbox', 'another person\'s mailbox');
        expectRefusal(await find(side, [BIANCA]), 'foreign_mailbox', 'only another person\'s mailbox');
      },
    },
    {
      name: 'ranks candidates 1, 2, 3 with no repeats, at most the limit, and reports each partition',
      async run(side) {
        const { synced } = await populate(side);
        const unknown: PartitionRef = { kind: 'site', site: OTHER_SITE };
        const answer = expectResult(await find(side, [ADELE, SITE_P, unknown]), 'find');
        ensure(answer.candidates.length <= LIMITS.candidates, 'within the limit');
        same(answer.candidates.map((c) => c.rank), answer.candidates.map((_, i) => i + 1), 'ranked from 1');
        const keys = answer.candidates.map((c) => `${JSON.stringify(c.partition)}|${c.itemId}|${c.chunk}`);
        ensure(new Set(keys).size === keys.length, 'no repeats');
        ensure(answer.candidates.every((c) => c.tagMatch === undefined), 'no tagMatch without a tag filter');
        same(answer.partitions.map((p) => p.partition), [ADELE, SITE_P, unknown], 'one report per partition, in order');
        same(answer.partitions.map((p) => p.searched), [true, true, false], 'a partition never indexed is not searched');
        same(answer.partitions.map((p) => p.lastSuccess), [synced, synced, null], 'last success for age');
      },
    },
    {
      name: 'gives the asker\'s own mailbox on find its coverage and first-pass state as status does, and never the counts behind it',
      async run(side) {
        await side.harness.advanceClock(37 * 60 + 12);
        const { work, synced } = await populate(side);
        const own = async () => {
          const answer = expectResult(await find(side, [ADELE]), 'find');
          const mine = expectResult(await status(side, { kind: 'person', person: PEOPLE.adele }), 'status');
          const report = answer.partitions[0];
          same([report?.coverage, report?.firstPass], [reportFor(mine, ADELE)?.coverage, reportFor(mine, ADELE)?.firstPass], 'the figures status gives her, the same');
          return report;
        };
        same(await own(), { partition: ADELE, searched: true, lastSuccess: synced, coverage: 100, firstPass: 'running' }, 'her own mailbox in full, its age exact, its archive not walked yet');
        const without = (itemId: string, reason: string) => ({ change: 'without_text', itemId, contentVersion: 'v2', itemDate: '2026-11-05T09:00:00Z', reason });
        const items = [without(ITEMS.lunchPlan, 'unreadable'), without('AAMkAD-adele-photo', 'no_text')];
        expectResult(await write(side, work.adele, IN_INBOX, [], { items, fromCursor: 'handle-z', more: true }), 'items without text');
        same((await own())?.coverage, 66, 'two stored of three readable, rounded down; the photo is left out');
        expectResult(await walk(side, work.adele, IN_ARCHIVE), 'the archive walked');
        same((await own())?.firstPass, 'finished', 'finished once every source on the list is walked');
        const both = expectResult(await find(side, [ADELE, SITE_P]), 'find with a site');
        same(Object.keys(both.partitions[0] ?? {}).sort(), ['coverage', 'firstPass', 'lastSuccess', 'partition', 'searched'], 'never the counts behind it');
        await call(side, 'stop', { contract: V, requestId: requestId(), target: ADELE, requestedBy: ADMIN });
        const stopped = expectResult(await find(side, [ADELE]), 'after a stop').partitions[0];
        same([stopped?.searched, stopped?.coverage, stopped?.firstPass], [false, null, 'running'], 'a mailbox not searched covers nothing');
      },
    },
    {
      name: 'gives a site\'s last success on find rounded down to the hour, and never its coverage or first-pass state',
      async run(side) {
        // A minute and a second before an hour, on whatever clock the side keeps.
        const pastHour = (Date.parse(await side.harness.now()) % HOUR_MS) / 1000;
        await side.harness.advanceClock((2 * HOUR - pastHour - 61) % HOUR);
        const site = await siteWork(side);
        expectResult(await sendList(side, site, [IN_DOCUMENTS]), 'one drive');
        await side.harness.advanceClock(60);
        const late = await side.harness.now();
        expectResult(await write(side, site, IN_DOCUMENTS, SITE_ITEMS), 'a walk that ends a second before the hour');
        const hour = Date.parse(late) - (HOUR - 1) * 1000;
        same(hour % HOUR_MS, 0, 'a second before the hour');
        same(await firstPass(side, SITE_P), 'finished', 'an administrator sees the first pass finished');
        same(Date.parse(reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), SITE_P)?.lastSuccess ?? ''), Date.parse(late), 'and the exact time');
        const report = async () => {
          const answer = expectResult(await find(side, [SITE_P]), 'find');
          same(answer.partitions.length, 1, 'one report');
          const [only] = answer.partitions;
          same(Object.keys(only ?? {}).sort(), ['lastSuccess', 'partition', 'searched'], 'no coverage or first-pass state, whoever asks');
          return Date.parse(only?.lastSuccess ?? '');
        };
        same(await report(), hour, 'its last success rounded down to the hour');
        await side.harness.advanceClock(1);
        const next = await nextSiteWork(side);
        expectResult(await sendList(side, next, [IN_DOCUMENTS]), 'the list again');
        expectResult(await walk(side, next, IN_DOCUMENTS), 'walked again, past the next hour');
        same(await report(), hour + HOUR_MS, 'the next hour, rounded down again');
      },
    },
    {
      name: 'refuses a question longer than the limit, and takes one exactly at it',
      async run(side) {
        await populate(side);
        expectRefusal(await find(side, [ADELE], {}, 'x'.repeat(LIMITS.questionChars + 1)), 'question_too_long', 'too long');
        expectResult(await find(side, [ADELE], {}, 'x'.repeat(LIMITS.questionChars)), 'at the limit');
      },
    },
    {
      name: 'refuses more sites than the limit rather than dropping any, and takes the own mailbox and exactly the limit',
      async run(side) {
        const tooMany = expectRefusal(await find(side, [ADELE, ...sites(LIMITS.sitesPerFind + 1)]), 'too_many_partitions', 'one site too many');
        ensure(tooMany.refusal.kind === 'refused', 'the person names sites');
        expectResult(await find(side, [ADELE, ...sites(LIMITS.sitesPerFind)]), 'at the limit');
      },
    },
    {
      name: 'keeps to the date range, inclusive',
      async run(side) {
        await populate(side);
        const answer = expectResult(await find(side, [ADELE], { dates: { from: '2026-11-05T09:00:00Z', to: '2026-11-07T09:00:00Z' } }), 'find');
        const ids = new Set(answer.candidates.map((c) => c.itemId));
        ensure(!ids.has(ITEMS.renewalQuote), 'before the range');
        ensure(ids.has(ITEMS.lunchPlan) && ids.has(ITEMS.identityNote), 'both ends included');
        expectRefusal(await find(side, [ADELE], { dates: { from: '2026-11-07T00:00:00Z', to: '2026-11-01T00:00:00Z' } }), 'invalid_request', 'a range that ends before it starts');
      },
    },
    {
      name: 'tags items by the names in the list sent with the write, puts items carrying a named tag first and marks them, then fills from the rest marked false',
      async run(side) {
        await populate(side);
        const answer = expectResult(await find(side, [ADELE, SITE_P], { filterTags: [FABRIKAM_TAG] }, 'lunch'), 'find');
        const marks = answer.candidates.map((c) => c.tagMatch);
        ensure(marks.every((m) => m !== undefined), 'every candidate marked');
        const firstUntagged = marks.indexOf(false);
        ensure(firstUntagged === -1 || marks.slice(firstUntagged).every((m) => m === false), 'tagged first');
        // Name match: "Fabrikam" appears in these items' subjects or text, and in no other.
        const tagged = new Set<string>([ITEMS.renewalQuote, ITEMS.identityNote, ITEMS.scopeDoc]);
        ensure(answer.candidates.every((c) => (c.tagMatch === true) === tagged.has(c.itemId)), 'marked truly');
        ensure(answer.candidates.some((c) => c.tagMatch === false), 'filled from untagged items');
      },
    },
    {
      name: 'forgets an item at once, counts what it removed, and does it once',
      async run(side) {
        await populate(side);
        const before = await side.harness.vectors(ADELE);
        const forget = { contract: V, partition: ADELE, items: [{ source: IN_INBOX, itemId: ITEMS.renewalQuote, reason: 'not_in_own_mailbox' }] };
        same(expectResult(await call(side, 'forget', forget), 'forget').forgotten, 1, 'one item');
        ensure((await side.harness.vectors(ADELE)) === before - 2, 'both its chunks gone');
        same(expectResult(await call(side, 'forget', forget), 'again').forgotten, 0, 'nothing the second time');
        const answer = expectResult(await find(side, [ADELE]), 'find');
        ensure(!answer.candidates.some((c) => c.itemId === ITEMS.renewalQuote), 'not found afterwards');
        expectResult(await call(side, 'forget', { contract: V, partition: SITE_P, items: [{ source: IN_DOCUMENTS, itemId: ITEMS.scopeDoc, reason: 'policy_blocked' }] }), 'policy on a site');
      },
    },
    {
      name: 'refuses to forget for a reason the refusal table says to keep, or a mailbox reason on a site',
      async run(side) {
        await populate(side);
        for (const reason of ['file_unavailable_to_caller', 'key_or_personal_rule', 'read_throttled', 'read_timed_out', 'label_unreadable']) {
          expectRefusal(await call(side, 'forget', { contract: V, partition: SITE_P, items: [{ source: IN_DOCUMENTS, itemId: ITEMS.scopeDoc, reason }] }), 'invalid_request', 'a keep reason');
        }
        expectRefusal(
          await call(side, 'forget', { contract: V, partition: SITE_P, items: [{ source: IN_DOCUMENTS, itemId: ITEMS.scopeDoc, reason: 'not_in_own_mailbox' }] }),
          'invalid_request',
          'a mailbox reason on a site',
        );
        ensure((await side.harness.vectors(SITE_P)) === ROWS.site, 'nothing removed');
      },
    },
    {
      name: 'names each candidate by its source, and forgets an item in one drive without touching the same id in another',
      async run(side) {
        const { work } = await populate(side);
        expectResult(await write(side, work.site, IN_RECORDS, [RETENTION]), 'write the second drive');
        ensure((await side.harness.vectors(SITE_P)) === ROWS.site + 1, 'both drives held under one id');
        const answer = expectResult(await find(side, [SITE_P], {}, 'Contoso migration plan retention schedule'), 'find');
        const sources = answer.candidates.filter((c) => c.itemId === ITEMS.migrationPlan).map((c) => JSON.stringify(c.source));
        ensure(sources.includes(JSON.stringify(IN_DOCUMENTS)) && sources.includes(JSON.stringify(IN_RECORDS)), 'one id, told apart by source');
        const forget = { contract: V, partition: SITE_P, items: [{ source: IN_RECORDS, itemId: ITEMS.retention, reason: 'policy_blocked' }] };
        same(expectResult(await call(side, 'forget', forget), 'forget').forgotten, 1, 'one item');
        ensure((await side.harness.vectors(SITE_P)) === ROWS.site, 'the other drive keeps its item');
        const removal = { change: 'removed', itemId: ITEMS.migrationPlan };
        same(expectResult(await write(side, work.site, IN_RECORDS, [], { items: [removal] }), 'a removal in the second drive').removed, 0, 'nothing held there now');
        ensure((await side.harness.vectors(SITE_P)) === ROWS.site, 'a removal under one drive leaves the same id in another');
        const after = expectResult(await find(side, [SITE_P], {}, 'Contoso migration plan retention schedule'), 'find');
        ensure(after.candidates.some((c) => c.itemId === ITEMS.migrationPlan && c.source.kind === 'drive' && c.source.driveId === DOCUMENTS), 'still found in its own drive');
        ensure(!after.candidates.some((c) => c.source.kind === 'drive' && c.source.driveId === RECORDS), 'gone from the drive it was forgotten in');
        expectRefusal(
          await call(side, 'forget', { contract: V, partition: SITE_P, items: [{ source: IN_INBOX, itemId: ITEMS.scopeDoc, reason: 'policy_blocked' }] }),
          'invalid_request',
          'a mail folder on a site',
        );
      },
    },
    {
      name: 'a stop empties the target, reports the counts, stays done under the same request id, and refuses writes from the old opt-in',
      async run(side) {
        const records = await populate(side);
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const id = requestId();
        const before = await side.harness.count(ADELE);
        const stop = expectResult(await call(side, 'stop', { contract: V, requestId: id, target: ADELE, requestedBy: ADMIN }), 'stop');
        same(stop.kind, 'stop', 'kind');
        same(stop.requestId, id, 'request id');
        ensure(stop.countBefore === before && before > 0, 'count before');
        const status = expectResult(await call(side, 'clear_status', { contract: V, clearId: stop.clearId }), 'status');
        same(status.state, 'done', 'done');
        same(status.countAfter, 0, 'count after');
        ensure(status.record !== null && status.record > records.latest, 'a place in the record');
        ensure(status.backupExpiresAt !== null && Date.parse(status.backupExpiresAt) >= Date.parse(await side.harness.now()), 'when the last backup expires');
        same(expectResult(await call(side, 'stop', { contract: V, requestId: id, target: ADELE, requestedBy: ADMIN }), 'retry').clearId, stop.clearId, 'a retry is the same clear');
        ensure((await side.harness.count(ADELE)) === 0, 'empty');
        ensure((await side.harness.vectors(SITE_P)) === ROWS.site, 'nobody else touched');
        expectRefusal(await write(side, records.work.adele, IN_INBOX, ADELE_ITEMS), 'target_stopped', 'a write from before the stop');
        ensure(!(await takeAll(side)).some((w) => samePartition(w.partition, ADELE)), 'a stopped target is never handed out');
        const answer = expectResult(await find(side, [ADELE, SITE_P]), 'find');
        ensure(answer.candidates.every((c) => c.partition.kind === 'site'), 'the stopped mailbox gives nothing');
        same(answer.partitions.map((p) => p.searched), [false, true], 'and is reported as not searched');
      },
    },
    {
      name: 'a rebuild empties the target and lets it refill only if it was on',
      async run(side) {
        const records = await populate(side);
        const before = await side.harness.count(SITE_P);
        const rebuild = expectResult(await call(side, 'clear', { contract: V, requestId: requestId(), target: SITE_P, requestedBy: ADMIN }), 'rebuild');
        same(rebuild.kind, 'rebuild', 'kind');
        const status = expectResult(await call(side, 'clear_status', { contract: V, clearId: rebuild.clearId }), 'status');
        ensure(before > 0, 'something to empty');
        same([status.state, status.countBefore, status.countAfter], ['done', before, 0], 'emptied');
        ensure((await side.harness.count(SITE_P)) === 0, 'empty');
        expectRefusal(await write(side, records.work.site, IN_DOCUMENTS, SITE_ITEMS), 'epoch_changed', 'a write handed out before the rebuild');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const again = workFor(await takeAll(side), SITE_P);
        ensure(again.epoch !== records.work.site.epoch, 'a new epoch');
        same(again.cursors, [], 'its cursors went with it, so it is walked from the start');
        expectResult(await write(side, again, IN_DOCUMENTS, SITE_ITEMS), 'it was on, so it refills');
        await call(side, 'stop', { contract: V, requestId: requestId(), target: BIANCA, requestedBy: ADMIN });
        expectResult(await call(side, 'clear', { contract: V, requestId: requestId(), target: BIANCA, requestedBy: ADMIN }), 'rebuild a stopped mailbox');
        expectRefusal(await write(side, records.work.bianca, IN_INBOX, BIANCA_ITEMS), 'target_stopped', 'it was off, so it stays empty');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        ensure(!(await takeAll(side)).some((w) => samePartition(w.partition, BIANCA)), 'and is never handed out');
      },
    },
    {
      name: 'clears a person who has no partition yet, and answers not_found for an unknown clear',
      async run(side) {
        const stop = expectResult(await call(side, 'stop', { contract: V, requestId: requestId(), target: ADELE, requestedBy: { kind: 'system', id: 'offboarding' } }), 'stop');
        same(stop.countBefore, 0, 'nothing to count');
        expectRefusal(await optIn(side, ADELE, 0), 'stopped_since_seen', 'an opt-in agreed before the stop');
        expectRefusal(await call(side, 'clear_status', { contract: V, clearId: 'no-such-clear' }), 'not_found', 'unknown');
      },
    },
    {
      name: 'hands out one partition at a time, with its epoch, opt-in number and hold, and not again until the hold ends',
      async run(side) {
        same(expectResult(await call(side, 'due', { contract: V, policyRevision: 1, endedGrants: [] }), 'due').work, null, 'nothing is due when nothing is on');
        const a = expectResult(await optIn(side, ADELE, 0), 'opt in Adele');
        const b = expectResult(await optIn(side, BIANCA, a.record), 'opt in Bianca');
        const now = Date.parse(await side.harness.now());
        const works = await takeAll(side);
        same(works.length, 2, 'each once');
        const adele = workFor(works, ADELE);
        same([adele.optInRecord, workFor(works, BIANCA).optInRecord], [a.record, b.record], 'each with its own opt-in number');
        ensure(adele.epoch >= 1, 'an epoch');
        same([adele.cursors, adele.check, adele.pinned, adele.presenceCheck], [[], [], null, false], 'nothing stored yet, nothing to check, not pinned, no presence check yet');
        same(Date.parse(adele.heldUntil), now + LIMITS.holdSeconds * 1000, 'held for the hold time');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const renewal = expectResult(await optIn(side, ADELE, b.record, 'renewal'), 'renewal');
        same(workFor(await takeAll(side), ADELE).optInRecord, renewal.record, 'the newest opt-in after a renewal');
      },
    },
    {
      name: 'stores the cursor in the same step as the write, and hands it back for each folder or drive',
      async run(side) {
        const { work } = await populate(side);
        expectResult(await write(side, work.adele, IN_INBOX, [], { fromCursor: 'handle-inbox-old', cursor: 'handle-inbox-new', items: [] }), 'an empty page');
        expectResult(await write(side, work.adele, IN_ARCHIVE, [], { cursor: 'handle-archive' }), 'another folder');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const again = workFor(await takeAll(side), ADELE);
        const stored = new Map(again.cursors.map((c) => [JSON.stringify(c.source), c.cursor]));
        same([stored.get(JSON.stringify(IN_INBOX)), stored.get(JSON.stringify(IN_ARCHIVE)), stored.size], ['handle-inbox-new', 'handle-archive', 2], 'one handle per source, the newest');
      },
    },
    {
      name: 'takes a write only under the epoch and opt-in it handed out, and refuses one that breaks the schema\'s rules',
      async run(side) {
        const { work } = await populate(side);
        expectRefusal(await write(side, { ...work.adele, epoch: work.adele.epoch + 1 }, IN_INBOX, ADELE_ITEMS), 'epoch_changed', 'an epoch not handed out');
        expectRefusal(await write(side, work.site, IN_INBOX, SITE_ITEMS), 'invalid_request', 'a mail folder on a site');
        const many = Array.from({ length: LIMITS.batchItems + 1 }, (_, i) => ({ ...ADELE_ITEMS[0], itemId: `item-${i}` }) as SeedItem);
        expectRefusal(await write(side, work.adele, IN_INBOX, many), 'invalid_request', 'more items than a batch');
        const skipped = { ...changed(ADELE_ITEMS[1] as SeedItem), chunks: [{ number: 1, text: 'lunch' }] };
        expectRefusal(await write(side, work.adele, IN_INBOX, [], { items: [skipped] }), 'invalid_request', 'chunks not numbered from zero');
        const again = expectResult(await write(side, work.adele, IN_INBOX, ADELE_ITEMS), 'the same write again');
        same(again.written, ADELE_ITEMS.length, 'written');
        same(await side.harness.vectors(ADELE), ROWS.adele, 'replaced, never added to');
        await call(side, 'stop', { contract: V, requestId: requestId(), target: ADELE, requestedBy: ADMIN });
        expectRefusal(await checkResults(side, work.adele, [{ source: IN_INBOX, itemId: ITEMS.lunchPlan, outcome: 'allowed' }], await side.harness.now()), 'target_stopped', 'a check under an opt-in older than the stop');
      },
    },
    {
      name: 'takes a write or check result only under the current lease, before its hold ends',
      async run(side) {
        const { work } = await populate(side);
        const first = work.adele;
        const [renewal, lunch, identity] = ADELE_ITEMS as [SeedItem, SeedItem, SeedItem];
        expectResult(await write(side, first, IN_INBOX, [renewal], { fromCursor: null, cursor: 'walk-a-1', more: true }), 'the first holder, inside its hold');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        expectRefusal(await write(side, first, IN_INBOX, [identity], { fromCursor: 'walk-a-1', cursor: 'walk-a-2', more: false }), 'lease_lost', 'the hold ended, before anyone else was handed it');
        const second = workFor(await takeAll(side), ADELE);
        ensure(second.lease !== first.lease, 'a new lease for the new handing out');
        same(second.cursors.find((c) => JSON.stringify(c.source) === JSON.stringify(IN_INBOX))?.cursor, 'walk-a-1', 'the cursor the first holder stored, and not one it was refused');
        expectRefusal(await write(side, first, IN_INBOX, [identity], { fromCursor: 'walk-a-1', cursor: 'walk-a-stale', more: false }), 'lease_lost', 'the first holder, after the handover');
        expectRefusal(await checkResults(side, first, [{ source: IN_INBOX, itemId: lunch.itemId, outcome: 'removed' }], await side.harness.now()), 'lease_lost', 'a check result from the first holder');
        expectRefusal(await write(side, { ...second, lease: 'not-a-lease' }, IN_INBOX, [identity]), 'lease_lost', 'a lease due never handed out');
        same(await side.harness.vectors(ADELE), ROWS.adele, 'nothing the refused calls carried was stored or deleted');
        expectResult(await write(side, second, IN_INBOX, [identity], { fromCursor: 'walk-a-1', cursor: 'walk-b-1', more: false }), 'the current holder');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        same(workFor(await takeAll(side), ADELE).cursors.find((c) => JSON.stringify(c.source) === JSON.stringify(IN_INBOX))?.cursor, 'walk-b-1', 'the current holder\'s cursor stands');
      },
    },
    {
      name: 'a walk from the start deletes what it did not send once it ends, and a removal drops the item at once',
      async run(side) {
        const { work } = await populate(side);
        const [renewal, lunch, identity] = ADELE_ITEMS as [SeedItem, SeedItem, SeedItem];
        expectResult(await write(side, work.adele, IN_INBOX, [renewal], { fromCursor: null, cursor: 'walk-1', more: true }), 'the first page of a new walk');
        same(await side.harness.vectors(ADELE), ROWS.adele, 'nothing deleted while the walk is open');
        const end = expectResult(await write(side, work.adele, IN_INBOX, [identity], { fromCursor: 'walk-1', cursor: 'walk-2', more: false }), 'its last page');
        same(end.removed, 1, 'the item the walk did not send');
        const answer = expectResult(await find(side, [ADELE], {}, 'Northwind Traders lunch'), 'find');
        ensure(!answer.candidates.some((c) => c.itemId === lunch.itemId), 'gone');
        same(await side.harness.vectors(ADELE), ROWS.adele - 1, 'the rest kept');
        const delta = expectResult(await write(side, work.adele, IN_INBOX, [], { fromCursor: 'walk-2', cursor: 'walk-3', items: [{ change: 'removed', itemId: renewal.itemId }] }), 'a delta page');
        same([delta.written, delta.removed], [0, 1], 'the removal, and nothing else');
        same(await side.harness.vectors(ADELE), 2, 'only the identity note is left');
      },
    },
    {
      name: 'hands out items for checking once their confirmation is 18 hours old, and deletes any not confirmed within 24',
      async run(side) {
        await populate(side);
        await side.harness.advanceClock(LIMITS.recheckHours * HOUR);
        const work = workFor(await takeAll(side), ADELE);
        same(work.check.map((c) => c.itemId).sort(), ADELE_ITEMS.map((i) => i.itemId).sort(), 'each item once, by source and id');
        ensure(work.check.every((c) => JSON.stringify(c.source) === JSON.stringify(IN_INBOX)), 'named by the folder it was written under');
        const now = await side.harness.now();
        const answer = expectResult(
          await checkResults(side, work, [
            { source: IN_INBOX, itemId: ITEMS.renewalQuote, outcome: 'allowed' },
            { source: IN_INBOX, itemId: ITEMS.lunchPlan, outcome: 'removed' },
            { source: IN_INBOX, itemId: ITEMS.identityNote, outcome: 'try_again' },
          ], now),
          'check results',
        );
        same([answer.confirmed, answer.removed], [1, 1], 'confirmed and removed');
        same(await side.harness.vectors(ADELE), 4, 'the removed item is gone at once');
        await side.harness.advanceClock((LIMITS.confirmHours - LIMITS.recheckHours) * HOUR);
        same(await side.harness.vectors(ADELE), 2, 'the item that was only tried again is gone at 24 hours');
        const found = expectResult(await find(side, [ADELE], {}, 'Fabrikam renewal quote MFA rollout'), 'find');
        same([...new Set(found.candidates.map((c) => c.itemId))], [ITEMS.renewalQuote], 'only the confirmed item is found');
      },
    },
    {
      name: 'hands out up to 200 items to check, oldest first, under one lease, and takes their results in calls of at most 20 under it',
      async run(side) {
        const { work } = await populate(side);
        // Adele's own three items are the oldest; these come a second later, a delta page at a time.
        await side.harness.advanceClock(1);
        const bulk = Array.from({ length: LIMITS.checkItems + 10 }, (_, i) => ({ ...ADELE_ITEMS[0], itemId: `bulk-${String(i).padStart(3, '0')}` }) as SeedItem);
        for (let at = 0; at < bulk.length; at += LIMITS.batchItems) {
          expectResult(await write(side, work.adele, IN_INBOX, bulk.slice(at, at + LIMITS.batchItems), { fromCursor: `bulk-${at}`, cursor: `bulk-${at + LIMITS.batchItems}`, more: false }), 'a page of more mail');
        }
        await side.harness.advanceClock(LIMITS.recheckHours * HOUR);
        const first = workFor(await takeAll(side), ADELE);
        same(first.check.length, LIMITS.checkItems, 'the list is full, and no longer');
        same(new Set(first.check.map((c) => c.itemId)).size, LIMITS.checkItems, 'each item once');
        ensure(ADELE_ITEMS.every((i) => first.check.some((c) => c.itemId === i.itemId)), 'the oldest confirmations are on it');
        const now = await side.harness.now();
        const answers = first.check.map((c) => ({ ...c, outcome: 'allowed' }));
        expectRefusal(await checkResults(side, first, answers.slice(0, LIMITS.batchItems + 1), now), 'invalid_request', 'more answers than a batch in one call');
        let confirmed = 0;
        for (let at = 0; at < answers.length; at += LIMITS.batchItems) {
          confirmed += expectResult(await checkResults(side, first, answers.slice(at, at + LIMITS.batchItems), now), 'one batch of the list, under the same lease').confirmed;
        }
        same(confirmed, LIMITS.checkItems, 'every batch under the one lease is taken');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const next = workFor(await takeAll(side), ADELE);
        const handed = new Set(first.check.map((c) => c.itemId));
        same(next.check.length, ADELE_ITEMS.length + bulk.length - LIMITS.checkItems, 'only what the first list left out');
        ensure(next.check.every((c) => !handed.has(c.itemId)), 'nothing confirmed is handed out again');
      },
    },
    {
      name: 'never confirms an item under a folder or drive it is not in',
      async run(side) {
        const { work } = await populate(side);
        expectResult(await write(side, work.site, IN_RECORDS, [RETENTION]), 'the second drive');
        await side.harness.advanceClock(LIMITS.recheckHours * HOUR);
        const now = await side.harness.now();
        const due = await takeAll(side);
        const mail = expectResult(
          await checkResults(side, workFor(due, ADELE), [
            { source: IN_ARCHIVE, itemId: ITEMS.renewalQuote, outcome: 'allowed' },
            { source: IN_INBOX, itemId: ITEMS.lunchPlan, outcome: 'allowed' },
            { source: IN_INBOX, itemId: ITEMS.identityNote, outcome: 'allowed' },
          ], now),
          'mail',
        );
        same(mail.confirmed, 2, 'the id under the wrong folder confirms nothing');
        // migrationPlan and retention share an id. Confirming it under RECORDS is the retention schedule, not the plan.
        const files = expectResult(
          await checkResults(side, workFor(due, SITE_P), [
            { source: IN_RECORDS, itemId: ITEMS.migrationPlan, outcome: 'allowed' },
            { source: IN_DOCUMENTS, itemId: ITEMS.scopeDoc, outcome: 'allowed' },
          ], now),
          'files',
        );
        same(files.confirmed, 2, 'each confirms the item in its own drive');
        await side.harness.advanceClock((LIMITS.confirmHours - LIMITS.recheckHours) * HOUR);
        const inMail = expectResult(await find(side, [ADELE], {}, 'Fabrikam renewal quote'), 'find');
        ensure(!inMail.candidates.some((c) => c.itemId === ITEMS.renewalQuote), 'the inbox item was never confirmed, so it expired');
        ensure(inMail.candidates.some((c) => c.itemId === ITEMS.identityNote), 'the confirmed ones stay');
        const inSite = expectResult(await find(side, [SITE_P], {}, 'Contoso migration plan retention schedule'), 'find');
        ensure(!inSite.candidates.some((c) => c.source.kind === 'drive' && c.source.driveId === DOCUMENTS && c.itemId === ITEMS.migrationPlan), 'the plan was never confirmed');
        ensure(inSite.candidates.some((c) => c.source.kind === 'drive' && c.source.driveId === RECORDS), 'the retention schedule was');
      },
    },
    {
      name: 'a new policy revision puts every item up for checking at once, and an older one changes nothing',
      async run(side) {
        await populate(side);
        await side.harness.advanceClock(LIMITS.holdSeconds);
        same(expectResult(await call(side, 'policy_revision', { contract: V, revision: 1 }), 'the same revision').revision, 1, 'recorded');
        ensure((await takeAll(side)).every((w) => w.check.length === 0), 'nothing to check yet');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        same(expectResult(await call(side, 'policy_revision', { contract: V, revision: 2 }), 'a rule changed').revision, 2, 'the new revision');
        same(expectResult(await call(side, 'policy_revision', { contract: V, revision: 1 }), 'a late, older one').revision, 2, 'the highest stays');
        const works = await takeAll(side, 2);
        same(workFor(works, ADELE).check.length, ADELE_ITEMS.length, 'Adele\'s items');
        same(workFor(works, SITE_P).check.length, SITE_ITEMS.length, 'the site\'s items');
        const bianca = workFor(works, BIANCA);
        await checkResults(side, bianca, bianca.check.map((c) => ({ ...c, outcome: 'allowed' })), await side.harness.now());
        await side.harness.advanceClock(LIMITS.holdSeconds);
        same(workFor(await takeAll(side, 2), BIANCA).check, [], 'checked, so nothing due');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        same(workFor(await takeAll(side, 3), BIANCA).check.length, BIANCA_ITEMS.length, 'a rise carried on due starts it too');
      },
    },
    {
      name: 'check_now marks the items named that it holds due at once, lists them before those due by age, and keeps them due until a check made after the ask confirms them',
      async run(side) {
        const { synced } = await populate(side);
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const asked = [
          { source: IN_INBOX, itemId: ITEMS.renewalQuote },
          { source: IN_ARCHIVE, itemId: ITEMS.identityNote },
          { source: IN_INBOX, itemId: 'AAMkAGI2-never-written' },
        ];
        same(expectResult(await checkNow(side, ADELE, asked), 'check now').marked, 1, 'only the item held under the folder named');
        same(expectResult(await checkNow(side, ADELE, asked.slice(0, 1)), 'asked again').marked, 1, 'asking again marks it again');
        same(await side.harness.vectors(ADELE), ROWS.adele, 'nothing removed by the ask');
        const first = await dueOnce(side);
        ensure(samePartition(first.partition, ADELE), 'the partition asked about');
        same(first.check, [{ source: IN_INBOX, itemId: ITEMS.renewalQuote }], 'the item, once, and nothing not yet due');
        expectResult(await checkResults(side, first, [{ source: IN_INBOX, itemId: ITEMS.renewalQuote, outcome: 'allowed' }], synced), 'a check made before the ask');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const again = workFor(await takeAll(side), ADELE);
        same(again.check, [{ source: IN_INBOX, itemId: ITEMS.renewalQuote }], 'still due after a check made before the ask');
        expectResult(await checkResults(side, again, [{ source: IN_INBOX, itemId: ITEMS.renewalQuote, outcome: 'allowed' }], await side.harness.now()), 'checked now');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        ensure((await takeAll(side)).every((w) => w.check.length === 0), 'nothing due once it is checked');
        // The other two are now due by age; the one just checked is not, until it is asked about again.
        await side.harness.advanceClock(LIMITS.recheckHours * HOUR - 3 * LIMITS.holdSeconds);
        expectResult(await checkNow(side, ADELE, [{ source: IN_INBOX, itemId: ITEMS.renewalQuote }]), 'asked about again');
        await side.harness.advanceClock(1);
        const mixed = workFor(await takeAll(side), ADELE);
        same(mixed.check[0], { source: IN_INBOX, itemId: ITEMS.renewalQuote }, 'the item asked about before those due by age, though it is the newest');
        same(mixed.check.slice(1).map((c) => c.itemId).sort(), [ITEMS.lunchPlan, ITEMS.identityNote].sort(), 'then those due by age');
      },
    },
    {
      name: 'check_now with no items marks every item the partition holds, hands it out before partitions whose turn comes first, and only a check result removes one',
      async run(side) {
        await populate(side);
        await side.harness.advanceClock(LIMITS.holdSeconds);
        // Hand the site out last, so in its usual turn it would come after the others.
        for (let i = 0; i < 3; i += 1) {
          if (samePartition((await dueOnce(side)).partition, SITE_P)) break;
          await side.harness.advanceClock(1);
        }
        await side.harness.advanceClock(LIMITS.holdSeconds);
        same(expectResult(await checkNow(side, SITE_P, null), 'check the site now').marked, SITE_ITEMS.length, 'every item the site holds');
        same(await side.harness.vectors(SITE_P), ROWS.site, 'nothing removed by the ask');
        const found = expectResult(await find(side, [SITE_P], {}, 'Contoso migration plan'), 'find');
        ensure(found.candidates.some((c) => c.itemId === ITEMS.migrationPlan), 'nothing hidden by the ask');
        const work = await dueOnce(side);
        ensure(samePartition(work.partition, SITE_P), 'the site goes first, ahead of its turn');
        same(work.check.map((c) => c.itemId).sort(), SITE_ITEMS.map((i) => i.itemId).sort(), 'each of its items');
        const answer = expectResult(
          await checkResults(side, work, [
            { source: IN_DOCUMENTS, itemId: ITEMS.migrationPlan, outcome: 'removed' },
            { source: IN_DOCUMENTS, itemId: ITEMS.scopeDoc, outcome: 'allowed' },
          ], await side.harness.now()),
          'check results',
        );
        same([answer.confirmed, answer.removed], [1, 1], 'confirmed and removed');
        same(await side.harness.vectors(SITE_P), ROWS.site - 2, 'the refused item goes, by its check result');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        same(workFor(await takeAll(side), SITE_P).check, [], 'nothing left due');
      },
    },
    {
      name: 'check_now marks nothing confirmed at the same instant as the ask, as due counts it, and marks it once the clock has moved',
      async run(side) {
        // populate's writes confirm every item at this instant; the clock hasn't moved.
        await populate(side);
        same(expectResult(await checkNow(side, ADELE, [{ source: IN_INBOX, itemId: ITEMS.renewalQuote }]), 'named, at the same instant').marked, 0, 'an item confirmed at the ask is not due');
        same(expectResult(await checkNow(side, SITE_P, null), 'whole, at the same instant').marked, 0, 'nor is any item of a partition confirmed at the ask');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        ensure((await takeAll(side)).every((w) => w.check.length === 0), 'nothing due from an ask at the same instant');
        same(expectResult(await checkNow(side, ADELE, [{ source: IN_INBOX, itemId: ITEMS.renewalQuote }]), 'named, later').marked, 1, 'the item, once the clock has moved');
        same(expectResult(await checkNow(side, SITE_P, null), 'whole, later').marked, SITE_ITEMS.length, 'every item of the site, once the clock has moved');
      },
    },
    {
      name: 'check_now answers marked 0 for a target that is stopped or was never on, and refuses the firm, a source of the wrong kind and more items than the limit',
      async run(side) {
        await populate(side);
        expectResult(await call(side, 'stop', { contract: V, requestId: requestId(), target: BIANCA, requestedBy: ADMIN }), 'stop Bianca');
        same(expectResult(await checkNow(side, BIANCA, null), 'a stopped mailbox').marked, 0, 'nothing to check');
        same(expectResult(await checkNow(side, { kind: 'site', site: OTHER_SITE }, null), 'a site never on').marked, 0, 'nothing to check');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        ensure(!(await takeAll(side)).some((w) => samePartition(w.partition, BIANCA)), 'a stopped target is still never handed out');
        expectRefusal(await checkNow(side, FIRM, null), 'invalid_request', 'the whole firm');
        expectRefusal(await checkNow(side, ADELE, [{ source: IN_DOCUMENTS, itemId: ITEMS.renewalQuote }]), 'invalid_request', 'a drive under a mailbox');
        const many = Array.from({ length: LIMITS.checkNowItems + 1 }, (_, i) => ({ source: IN_INBOX, itemId: `AAMkAGI2-many-${i}` }));
        expectRefusal(await checkNow(side, ADELE, many), 'invalid_request', 'more items than one call takes');
        expectRefusal(await checkNow(side, ADELE, []), 'invalid_request', 'an empty list, which is not the whole partition');
      },
    },
    {
      name: 'holds each person to the question limit in the window, alone, and lets them ask again after it',
      async run(side) {
        for (let i = 0; i < LIMITS.findsPerPersonWindow; i += 1) expectResult(await find(side, [ADELE]), 'within the limit');
        const limited = expectRefusal(await find(side, [ADELE]), 'person_limit', 'one more');
        ensure(limited.refusal.kind === 'try_again', 'try again');
        expectResult(await call(side, 'find', { contract: V, person: PEOPLE.bianca, question: 'q', partitions: [BIANCA] }), 'Bianca is not limited');
        await side.harness.advanceClock(LIMITS.windowSeconds);
        expectResult(await find(side, [ADELE]), 'after the window');
      },
    },
    {
      name: 'answers firm_busy, as try again, when the firm is at its limit',
      async run(side) {
        await side.harness.throttle(1);
        const busy = expectRefusal(await find(side, [ADELE]), 'firm_busy', 'busy');
        ensure(busy.refusal.kind === 'try_again', 'try again');
        expectResult(await find(side, [ADELE]), 'served after');
      },
    },
    {
      name: 'numbers each tag list version it accepts, takes a resend as the same version, gives a list put back the way it was a new number, and refuses any other update as stale with the newest',
      async run(side) {
        const { work } = await populate(side);
        const v1 = known(side);
        same(v1.digest, LIST.digest, 'the first list, replacing none, was accepted');
        const resend = expectResult(await write(side, work.site, IN_DOCUMENTS, SITE_ITEMS, { update: describe(LIST, null) }), 'the same list again');
        same(resend.tagList, v1, 'a resend gets the newest version back and changes nothing');
        const both = listOf('both', [FABRIKAM_ENTRY, CONTOSO_ENTRY]);
        const v2 = await newList(side, work.site, IN_DOCUMENTS, both);
        ensure(v2.number > v1.number && v2.digest === both.digest, 'new content replacing the newest is a new number');
        const back = await newList(side, work.site, IN_DOCUMENTS, LIST);
        ensure(back.number > v2.number && back.digest === v1.digest, 'a list put back the way it was gets a new number, not its old one');
        const before = await side.harness.vectors(SITE_P);
        const late = listOf('late', [CONTOSO_ENTRY]);
        // Replaces v1, whose digest is the newest's again: the number doesn't match, so it is stale.
        const delayed = expectRefusal(await write(side, work.site, IN_RECORDS, [RETENTION], { list: late, update: describe(late, v1) }), 'tag_list_stale', 'a delayed update that replaces an older version');
        same(delayed.refusal.newest, back, 'the refusal names the newest version');
        expectRefusal(await write(side, work.site, IN_RECORDS, [RETENTION], { list: late, update: describe(late, null) }), 'tag_list_stale', 'an update that replaces none while a version is held');
        expectRefusal(await write(side, work.site, IN_RECORDS, [RETENTION], { list: late, update: describe(late, { number: back.number, digest: v2.digest }) }), 'tag_list_stale', 'the newest number with another digest');
        same(await side.harness.vectors(SITE_P), before, 'nothing in a refused write was stored');
        expectRefusal(await write(side, work.site, IN_RECORDS, [RETENTION], { list: late, update: describe(late, back), version: back }), 'invalid_request', 'an ordinary write with an update carries no version of its own');
      },
    },
    {
      name: 'takes an ordinary write only at the newest tag list version, by number and digest both, and stores nothing from one it refuses',
      async run(side) {
        const { work } = await populate(side);
        const v1 = known(side);
        const both = listOf('both', [FABRIKAM_ENTRY, CONTOSO_ENTRY]);
        const v2 = await newList(side, work.site, IN_DOCUMENTS, both);
        const before = await side.harness.vectors(SITE_P);
        for (const [version, why] of [
          [v1, 'an older version'],
          [{ number: v2.number + 5, digest: v2.digest }, 'a number it never gave'],
          [{ number: v2.number, digest: v1.digest }, 'the newest number with another digest'],
        ] as const) {
          const refused = expectRefusal(await write(side, work.site, IN_RECORDS, [RETENTION], { list: both, version, update: null }), 'tag_list_stale', why);
          same(refused.refusal.newest, v2, `${why}: the refusal names the newest`);
        }
        expectRefusal(await write(side, work.site, IN_RECORDS, [RETENTION], { list: both, version: null, update: null }), 'invalid_request', 'no version and no update');
        same(await side.harness.vectors(SITE_P), before, 'nothing from a refused write was stored');
        expectResult(await write(side, work.site, IN_RECORDS, [RETENTION], { list: both }), 'at the newest version');
        same(await side.harness.vectors(SITE_P), before + 1, 'stored');
      },
    },
    {
      name: 'removes the tags of a number a new version drops in every partition, and stores no tag whose number is not on the newest',
      async run(side) {
        const { work } = await populate(side);
        ensure(await carries(side, ADELE, FABRIKAM_TAG, ITEMS.renewalQuote, 'renewal quote'), 'Adele\'s item carries the tag');
        ensure(await carries(side, SITE_P, FABRIKAM_TAG, ITEMS.scopeDoc, 'signed scope'), 'the site\'s item carries it');
        const contoso = listOf('contoso', [CONTOSO_ENTRY]);
        // Sent on the site's work alone: Adele's partition was never in that write.
        await newList(side, work.site, IN_DOCUMENTS, contoso);
        ensure(!(await carries(side, ADELE, FABRIKAM_TAG, ITEMS.renewalQuote, 'renewal quote')), 'gone from Adele\'s mailbox');
        ensure(!(await carries(side, SITE_P, FABRIKAM_TAG, ITEMS.scopeDoc, 'signed scope')), 'gone from the site');
        expectResult(await write(side, work.adele, IN_INBOX, ADELE_ITEMS, { list: listOf('contoso', [CONTOSO_ENTRY, FABRIKAM_ENTRY]) }), 'a write whose entries still name the dropped number');
        ensure(!(await carries(side, ADELE, FABRIKAM_TAG, ITEMS.renewalQuote, 'renewal quote')), 'a number off the newest version is never stored');
      },
    },
    {
      name: 'tags a file whose library column equals a name or other name, ignoring case and extra spaces, never partway, and refuses column text on mail',
      async run(side) {
        const { work } = await populate(side);
        const both = listOf('both', [FABRIKAM_ENTRY, CONTOSO_ENTRY]);
        const budget = { change: 'changed', itemId: ITEMS.budget, contentVersion: 'v1', itemDate: '2026-10-12T12:00:00Z', names: { title: 'Budget.xlsx' }, chunks: [{ number: 0, text: 'Budget figures for the Northwind Traders project.' }], columns: ['  contoso   MIGRATION '] };
        const quarterly = { change: 'changed', itemId: '01FABRIKAM-site-file-009', contentVersion: 'v1', itemDate: '2026-10-14T12:00:00Z', names: { title: 'Quarterly.xlsx' }, chunks: [{ number: 0, text: 'Quarterly figures for the project.' }], columns: ['Contoso migration plan', 'Fabrikam renewal deal'] };
        expectResult(await write(side, work.site, IN_DOCUMENTS, [], { list: both, update: describe(both, known(side)), items: [budget, quarterly], fromCursor: 'handle-x', more: true }), 'files with column text');
        ensure(await carries(side, SITE_P, CONTOSO_TAG, ITEMS.budget, 'budget figures'), 'a column equal to a name, ignoring case and spaces');
        ensure(!(await carries(side, SITE_P, CONTOSO_TAG, quarterly.itemId, 'quarterly figures')), 'a column that only contains a name gives nothing');
        ensure(!(await carries(side, SITE_P, FABRIKAM_TAG, quarterly.itemId, 'quarterly figures')), 'nor for another entry');
        const mail = { ...changed(ADELE_ITEMS[1] as SeedItem), columns: ['Fabrikam'] };
        expectRefusal(await write(side, work.adele, IN_INBOX, [], { list: both, items: [mail] }), 'invalid_request', 'column text on mail');
      },
    },
    {
      name: 'replaces what it held for an item sent without text, and counts it for coverage by its reason, leaving out items with no text',
      async run(side) {
        const { work } = await populate(side);
        same(reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), SITE_P)?.coverage, 100, 'every readable item stored');
        const without = (itemId: string, reason: string) => ({ change: 'without_text', itemId, contentVersion: 'v2', itemDate: '2026-10-09T12:00:00Z', reason });
        const items = [without(ITEMS.scopeDoc, 'too_large'), without('01FABRIKAM-site-file-photo', 'no_text'), without('01FABRIKAM-site-file-locked', 'unreadable')];
        same(expectResult(await write(side, work.site, IN_DOCUMENTS, [], { items, fromCursor: 'handle-y', more: true }), 'items without text').written, 3, 'each counted as written');
        same(await side.harness.vectors(SITE_P), ROWS.site - 1, 'the vectors of the item that went over the size limit are gone');
        const answer = expectResult(await find(side, [SITE_P], {}, 'signed scope Fabrikam identity'), 'find');
        ensure(!answer.candidates.some((c) => c.itemId === ITEMS.scopeDoc), 'and it is not found');
        same(reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), SITE_P)?.coverage, 33, 'one stored of three readable, rounded down; the photo is left out');
      },
    },
    {
      name: 'answers status with the partitions that are on: a person sees only their own mailbox with its coverage and first-pass state, an administrator every partition, with those on sites only, and the signals',
      async run(side) {
        const { synced } = await populate(side);
        const adele = expectResult(await status(side, { kind: 'person', person: PEOPLE.adele }), 'Adele');
        same(adele.partitions, [{ partition: ADELE, lastSuccess: synced, lastError: null, coverage: 100, firstPass: 'running' }], 'her own mailbox, in full, its archive not walked yet');
        same(adele.signals, undefined, 'no signals for a person');
        same(expectResult(await status(side, { kind: 'person', person: PEOPLE.bianca }), 'Bianca').partitions.map((p) => p.partition), [BIANCA], 'Bianca\'s own only');
        const admin = expectResult(await status(side, ADMIN_VIEW), 'an administrator');
        same(admin.partitions.length, 3, 'every partition that is on');
        same(reportFor(admin, SITE_P), { partition: SITE_P, lastSuccess: synced, lastError: null, coverage: 100, firstPass: 'running' }, 'a site in full');
        for (const mailbox of [ADELE, BIANCA]) same(reportFor(admin, mailbox), { partition: mailbox, lastSuccess: synced, lastError: null }, 'a mailbox by age and error only, never its coverage or first-pass state');
        same((admin.signals ?? []).map((x) => x.signal), [...HEALTH_SIGNALS], 'every signal, in order');
        await call(side, 'stop', { contract: V, requestId: requestId(), target: BIANCA, requestedBy: ADMIN });
        ensure(reportFor(expectResult(await status(side, ADMIN_VIEW), 'after a stop'), BIANCA) === undefined, 'a stopped mailbox is not listed');
        same(expectResult(await status(side, { kind: 'person', person: PEOPLE.bianca }), 'Bianca after the stop').partitions, [], 'nor shown to its owner');
      },
    },
    {
      name: 'reports each health signal against its limit: work asked for, partitions gone stale unless their grant ended, the drills, and the presence check',
      async run(side) {
        await populate(side);
        const states = async () => signalStates(expectResult(await status(side, ADMIN_VIEW), 'status'));
        same(await states(), { sync_requests: 'ok', partitions_fresh: 'ok', clearing_drill: 'alert', restore_drill: 'alert', presence_check: 'ok' }, 'drills that never ran alert');
        await side.harness.recordDrill('clearing', true);
        await side.harness.recordDrill('restore', true);
        await side.harness.advanceClock(LIMITS.health.syncQuietMinutes * 60 + 60);
        same(await states(), { sync_requests: 'alert', partitions_fresh: 'ok', clearing_drill: 'ok', restore_drill: 'ok', presence_check: 'ok' }, 'no request for work in too long');
        await side.harness.advanceClock(LIMITS.health.staleHours * HOUR);
        await takeAll(side);
        same((await states()).sync_requests, 'ok', 'asked again');
        same((await states()).partitions_fresh, 'alert', 'no success for too long');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        await takeAll(side, 1, [ADELE, BIANCA, SITE_P]);
        same((await states()).partitions_fresh, 'ok', 'a partition whose grant ended is not a fault');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        await takeAll(side, 1, [ADELE, BIANCA]);
        same((await states()).partitions_fresh, 'alert', 'one not named again is no longer ended');
        await side.harness.recordDrill('restore', false);
        same((await states()).restore_drill, 'alert', 'a failed drill');
        await side.harness.advanceClock(LIMITS.health.clearingDrillDays * DAY);
        same((await states()).clearing_drill, 'alert', 'a drill too old');
      },
    },
    {
      name: 'counts a partition turned on again from when it was turned on, not from a success before its stop',
      async run(side) {
        const fresh = async () => signalFor(expectResult(await status(side, ADMIN_VIEW), 'status'), 'partitions_fresh');
        const first = expectResult(await optIn(side, ADELE, 0), 'opt in Adele');
        expectResult(await write(side, workFor(await takeAll(side), ADELE), IN_INBOX, ADELE_ITEMS), 'write Adele');
        const synced = await side.harness.now();
        same(await fresh(), { state: 'ok', at: synced }, 'fresh from its success');
        const stop = expectResult(await call(side, 'stop', { contract: V, requestId: requestId(), target: ADELE, requestedBy: ADMIN }), 'stop');
        ensure(stop.record !== null && stop.record > first.record, 'the stop has a later number');
        await side.harness.advanceClock(LIMITS.health.staleHours * HOUR + 60);
        expectResult(await optIn(side, ADELE, stop.record), 'opt back in after the stop');
        const back = await side.harness.now();
        same(reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), ADELE)?.lastSuccess, synced, 'its last success is still the one before the stop');
        same(await fresh(), { state: 'ok', at: back }, 'fresh from when it was turned on again');
        await side.harness.advanceClock(LIMITS.health.staleHours * HOUR + 60);
        same((await fresh()).state, 'alert', 'stale once it has gone too long without a success since');
      },
    },
    {
      name: 'marks a partition\'s work due a presence check once a week, says which of the items it stores, and alerts when more than one is missing',
      async run(side) {
        await populate(side);
        await side.harness.advanceClock(LIMITS.holdSeconds);
        ensure((await takeAll(side)).every((w) => !w.presenceCheck), 'not before a week');
        await side.harness.advanceClock(LIMITS.presenceEveryDays * DAY);
        const works = await takeAll(side);
        ensure(works.every((w) => w.presenceCheck), 'due once a week has passed');
        const site = workFor(works, SITE_P);
        expectResult(await write(side, site, IN_DOCUMENTS, SITE_ITEMS), 'the site written again');
        const asked = [
          { source: IN_DOCUMENTS, itemId: ITEMS.scopeDoc },
          { source: IN_RECORDS, itemId: ITEMS.migrationPlan },
          { source: IN_DOCUMENTS, itemId: ITEMS.migrationPlan },
          { source: IN_DOCUMENTS, itemId: 'no-such-item' },
        ];
        same(expectResult(await presence(side, site, asked), 'presence').stored, [asked[0], asked[2]], 'the items stored, under the source named, in the order asked');
        same(signalStates(expectResult(await status(side, ADMIN_VIEW), 'status')).presence_check, 'alert', 'two missing');
        expectResult(await presence(side, site, asked.slice(0, 1)), 'checked again');
        same(signalStates(expectResult(await status(side, ADMIN_VIEW), 'status')).presence_check, 'ok', 'none missing');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        ensure(!workFor(await takeAll(side), SITE_P).presenceCheck, 'not due again for a week');
        await side.harness.advanceClock(LIMITS.health.presenceCheckDays * DAY);
        same(signalStates(expectResult(await status(side, ADMIN_VIEW), 'status')).presence_check, 'alert', 'a check too old');
        expectRefusal(await presence(side, { ...site, lease: 'not-a-lease' }, asked), 'lease_lost', 'only under the current lease');
      },
    },
    {
      name: 'opens a run for a new subject, lists its file count and estimate, records the first approval by an administrator, and drops the run when the entry stops being a subject',
      async run(side) {
        const { work } = await populate(side);
        same(expectResult(await call(side, 'subject_runs', { contract: V }), 'runs').runs, [], 'none before a subject');
        const v2 = await newList(side, work.site, IN_DOCUMENTS, listOf('subject', [FABRIKAM_ENTRY, NORTHWIND_SUBJECT]));
        const [run] = expectResult(await call(side, 'subject_runs', { contract: V }), 'runs').runs;
        ensure(run !== undefined, 'a run for the new subject');
        same([run.tag, run.arrivedIn, run.state, run.approval], [NORTHWIND_TAG, v2, 'awaiting_approval', null], 'waiting for approval, by its number and the version it came in');
        same(run.files, SITE_ITEMS.length, 'the files indexed now');
        const approve = (id: string, tag: number, approvedBy: unknown) => call(side, 'approve_subject_run', { contract: V, requestId: id, tag, approvedBy });
        expectRefusal(await approve(requestId(), NORTHWIND_TAG, { kind: 'person', id: 'console' }), 'invalid_request', 'only an administrator approves');
        expectRefusal(await approve(requestId(), FABRIKAM_TAG, ADMIN), 'not_found', 'no run for a number that is not a new subject');
        const id = requestId();
        const approved = expectResult(await approve(id, NORTHWIND_TAG, ADMIN), 'approve');
        same([approved.run.state, approved.run.approval?.by], ['approved', ADMIN], 'approved, with who approved it');
        same(expectResult(await approve(id, NORTHWIND_TAG, ADMIN), 'the retry'), approved, 'a retry is the same request');
        const other = { kind: 'administrator', id: 'second-admin' } as const;
        same(expectResult(await approve(requestId(), NORTHWIND_TAG, other), 'a second approval').run.approval, approved.run.approval, 'the first approval stands');
        await newList(side, work.site, IN_DOCUMENTS, listOf('renamed', [FABRIKAM_ENTRY, { ...NORTHWIND_SUBJECT, name: 'Northwind' }]));
        same(expectResult(await call(side, 'subject_runs', { contract: V }), 'runs').runs.map((r) => r.state), ['approved'], 'a rename keeps the run and its approval');
        await newList(side, work.site, IN_DOCUMENTS, listOf('client', [FABRIKAM_ENTRY, { ...NORTHWIND_SUBJECT, type: 'client' }]));
        same(expectResult(await call(side, 'subject_runs', { contract: V }), 'runs').runs, [], 'no longer a subject, so no run');
      },
    },
    {
      name: 'pins a nightly walk to the newest version, takes its writes only at that version even after a newer arrives, and drops any tag off the newest',
      async run(side) {
        await populate(side);
        const v1 = known(side);
        await side.harness.startNightly();
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const works = await takeAll(side);
        ensure(works.length === 3 && works.every((w) => w.pinned !== null && w.pinned.number === v1.number && w.pinned.digest === v1.digest), 'every partition pinned to the newest');
        ensure(works.every((w) => w.cursors.length === 0), 'handed out without the cursors the walk has not made, so it is walked from the start');
        const site = workFor(works, SITE_P);
        const adele = workFor(works, ADELE);
        const contoso = listOf('contoso', [CONTOSO_ENTRY]);
        // A newer version arrives on a pinned write, which still carries the pinned version.
        const v2 = expectResult(await write(side, site, IN_DOCUMENTS, SITE_ITEMS, { update: describe(contoso, v1), more: true }), 'a list update on pinned work').tagList;
        ensure(v2 !== undefined && v2.number > v1.number, 'stored at once');
        expectResult(await write(side, adele, IN_INBOX, ADELE_ITEMS, { more: true }), 'a pinned write at the pinned version, after a newer one');
        ensure(!(await carries(side, ADELE, FABRIKAM_TAG, ITEMS.renewalQuote, 'renewal quote')), 'its tags off the newest version are dropped');
        expectRefusal(await write(side, adele, IN_INBOX, ADELE_ITEMS, { version: v2 }), 'tag_list_stale', 'a pinned write at the newest version, not the pinned one');
        expectRefusal(await write(side, adele, IN_INBOX, ADELE_ITEMS, { version: null, update: null }), 'tag_list_stale', 'a pinned write with no version');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const next = workFor(await takeAll(side), ADELE);
        same(next.pinned, v1, 'a partition still to count is handed out pinned again');
      },
    },
    {
      name: 'carries a pinned walk that outlives its hold on from the cursor it stored, counts it, and hands out a cursor the walk does not wait on',
      async run(side) {
        await populate(side);
        const v1 = known(side);
        await side.harness.startNightly();
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const first = workFor(await takeAll(side), ADELE);
        same([first.pinned, first.cursors], [v1, []], 'pinned, and walked from the start');
        expectResult(await write(side, first, IN_INBOX, ADELE_ITEMS, { fromCursor: null, cursor: 'pinned-1', more: true }), 'the walk\'s first page');
        // The archive had no cursor when the walk started, so the walk doesn't wait on it.
        expectResult(await write(side, first, IN_ARCHIVE, [], { items: [], fromCursor: null, cursor: 'archive-1', more: false }), 'a folder the walk does not wait on');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const next = workFor(await takeAll(side), ADELE);
        same(next.pinned, v1, 'still to count, so pinned again');
        same(next.cursors.map((c) => c.cursor).sort(), ['archive-1', 'pinned-1'], 'the cursor the pinned walk stored, and the one it does not wait on');
        expectResult(await write(side, next, IN_INBOX, [], { items: [], fromCursor: 'pinned-1', cursor: 'pinned-2', more: false }), 'the page that ends it, under the next hold');
        ensure(await carries(side, ADELE, FABRIKAM_TAG, ITEMS.renewalQuote, 'renewal quote'), 'what the walk sent before the hold ended is kept');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const works = await takeAll(side);
        same(workFor(works, ADELE).pinned, null, 'the walk carried on counted, so the partition is done with it');
        ensure([BIANCA, SITE_P].every((p) => workFor(works, p).pinned !== null), 'the others still to count');
      },
    },
    {
      name: 'cuts a pinned walk short when m365-mcp says it lost the pinned list, and starts again the next night',
      async run(side) {
        await populate(side);
        const v1 = known(side);
        await side.harness.startNightly();
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const site = workFor(await takeAll(side), SITE_P);
        expectResult(await write(side, site, IN_DOCUMENTS, SITE_ITEMS, { fromCursor: null, cursor: 'cut-1', more: true }), 'a pinned walk left open');
        expectRefusal(await call(side, 'pinned_list_lost', { contract: V, partition: site.partition, epoch: site.epoch, optInRecord: site.optInRecord, lease: 'not-a-lease', policyRevision: 1, pinned: v1 }), 'lease_lost', 'only under the current lease');
        expectResult(await call(side, 'pinned_list_lost', { contract: V, partition: site.partition, epoch: site.epoch, optInRecord: site.optInRecord, lease: site.lease, policyRevision: 1, pinned: v1 }), 'the list is lost');
        await side.harness.advanceClock(LIMITS.holdSeconds);
        ensure((await takeAll(side)).every((w) => w.pinned === null), 'the walk is cut short, so work is ordinary again');
        await side.harness.startNightly();
        await side.harness.advanceClock(LIMITS.holdSeconds);
        const again = await takeAll(side);
        ensure(again.every((w) => w.pinned?.number === v1.number && w.pinned.digest === v1.digest), 'it covered nothing, so the next night starts again, at the same version');
        same(workFor(again, SITE_P).cursors, [], 'from the start: nothing carries on from a walk cut short');
      },
    },
    {
      name: 'reports the first pass as running until a list arrives, and an empty list finishes it on its own, records a last success, and raises no stale alert',
      async run(side) {
        expectResult(await optIn(side, SITE_P, 0, 'site_added'), 'add the site');
        same(await firstPass(side, SITE_P), 'running', 'running before any list');
        await side.harness.advanceClock(LIMITS.health.staleHours * HOUR - HOUR);
        const work = workFor(await takeAll(side, 1, [], false), SITE_P);
        same(await firstPass(side, SITE_P), 'running', 'still running while the list hasn\'t arrived');
        const at = await side.harness.now();
        same(expectResult(await sendPart(side, work, 0, []), 'one empty last part').firstPass, 'finished', 'nothing to walk is a first pass finished');
        const admin = expectResult(await status(side, ADMIN_VIEW), 'status');
        same([reportFor(admin, SITE_P)?.lastSuccess, reportFor(admin, SITE_P)?.firstPass], [at, 'finished'], 'its last success is the list\'s, and status says finished');
        expectRefusal(await walk(side, work, IN_DOCUMENTS), 'invalid_request', 'a write for a source not on the empty list');
        await side.harness.advanceClock(2 * HOUR);
        same(signalStates(expectResult(await status(side, ADMIN_VIEW), 'status')).partitions_fresh, 'ok', 'a healthy empty partition is not stale');
      },
    },
    {
      name: 'takes a list of 5,001 sources in two parts, refuses one part of 5,001, and finishes the first pass only on the page that ends the last walk',
      async run(side) {
        const work = await siteWork(side);
        const drives = bulkDrives(LIMITS.sourcesPerPart + 1);
        expectRefusal(await sendPart(side, work, 0, drives), 'invalid_request', 'one part over the limit, by the shape');
        same(expectResult(await sendList(side, work, drives), 'the list in two parts').firstPass, 'running', 'running, with nothing walked');
        const [lastDrive, ...rest] = [...drives].reverse() as [Source, ...Source[]];
        for (const drive of rest) expectResult(await walk(side, work, drive), 'a walk of one drive');
        const first = expectResult(await walk(side, work, lastDrive, { more: true }), 'the first page of the last walk');
        ensure(first.written === 0, 'an empty page');
        same(await firstPass(side, SITE_P), 'running', 'still running while the last walk is open');
        expectResult(await walk(side, work, lastDrive, { fromCursor: 'handle-last', more: false }), 'the page that ends it');
        same(await firstPass(side, SITE_P), 'finished', 'finished once every walk has ended');
      },
    },
    {
      name: 'a list whose last part never arrives before the hold ends leaves the stored list in place, and the next work\'s part 1 without its part 0 is refused',
      async run(side) {
        const first = await siteWork(side);
        expectResult(await sendList(side, first, [IN_DOCUMENTS, IN_RECORDS]), 'a whole list of two drives');
        expectResult(await walk(side, first, IN_DOCUMENTS), 'one of them walked');
        const second = await nextSiteWork(side);
        expectResult(await sendPart(side, second, 0, [IN_DOCUMENTS], { last: false }), 'part 0 of a list without the other drive');
        expectRefusal(await walk(side, second, IN_DOCUMENTS), 'invalid_request', 'a write while this work\'s list isn\'t whole');
        same(await firstPass(side, SITE_P), 'running', 'the unfinished list replaced nothing, so the drive never walked still counts');
        const third = await nextSiteWork(side);
        expectRefusal(await sendPart(side, third, 1, [IN_OTHER_DRIVE]), 'invalid_request', 'part 1 under a new lease, without its part 0');
        same(expectResult(await sendList(side, third, [IN_DOCUMENTS, IN_RECORDS]), 'the list again from part 0').firstPass, 'running', 'still running');
        expectResult(await walk(side, third, IN_RECORDS), 'the other drive walked');
        same(await firstPass(side, SITE_P), 'finished', 'finished');
      },
    },
    {
      name: 'refuses a part out of order, a source named twice and a source of the wrong kind, and the list starts again from part 0',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        expectRefusal(await sendPart(side, work, 2, [IN_RECORDS]), 'invalid_request', 'part 2 after part 0');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS]), 'invalid_request', 'part 1, now that the list was dropped');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0 again');
        expectRefusal(await sendPart(side, work, 1, [IN_DOCUMENTS]), 'invalid_request', 'a source part 0 already named');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS]), 'invalid_request', 'dropped again');
        expectRefusal(await sendPart(side, work, 0, [IN_INBOX]), 'invalid_request', 'a mail folder on a site');
        expectRefusal(await walk(side, work, IN_DOCUMENTS), 'invalid_request', 'no write while no list is whole');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        expectResult(await sendPart(side, work, 1, [IN_RECORDS]), 'part 1, the last');
        expectResult(await walk(side, work, IN_RECORDS), 'a write once the list is whole');
      },
    },
    {
      name: 'takes a resent part once: a middle part resent after its answer was lost is kept once, and the next part is still accepted',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        const middle = expectResult(await sendPart(side, work, 1, [IN_RECORDS], { last: false }), 'part 1');
        same(expectResult(await sendPart(side, work, 1, [IN_RECORDS], { last: false }), 'part 1 resent'), middle, 'the same answer');
        expectResult(await sendPart(side, work, 2, [IN_OTHER_DRIVE]), 'part 2 after the resend');
        for (const drive of [IN_DOCUMENTS, IN_RECORDS, IN_OTHER_DRIVE]) expectResult(await walk(side, work, drive), 'each drive is on the list');
        same(await firstPass(side, SITE_P), 'finished', 'the list is the three drives, each once');
      },
    },
    {
      name: 'answers an empty last part resent after its answer was lost with the same answer, records no second last success, and keeps the list closed',
      async run(side) {
        const work = await siteWork(side);
        const at = await side.harness.now();
        const first = expectResult(await sendPart(side, work, 0, []), 'an empty list');
        await side.harness.advanceClock(60);
        same(expectResult(await sendPart(side, work, 0, []), 'resent'), first, 'the answer it was given');
        same(reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), SITE_P)?.lastSuccess, at, 'no second last success');
        expectRefusal(await sendPart(side, work, 1, [IN_DOCUMENTS]), 'invalid_request', 'a part after the last');
        expectRefusal(await sendPart(side, work, 0, [IN_DOCUMENTS]), 'invalid_request', 'another part 0 under the same revision');
        same(expectResult(await sendPart(side, work, 0, []), 'resent again'), first, 'the receipt still says the last part, and still answers it');
        expectRefusal(await walk(side, work, IN_DOCUMENTS), 'invalid_request', 'the closed list is still empty');
      },
    },
    {
      name: 'answers a last part resent after another walk changed the first-pass state with the answer recorded the first time',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        const last = expectResult(await sendPart(side, work, 1, [IN_RECORDS]), 'part 1, the last');
        same(last.firstPass, 'running', 'nothing walked yet');
        expectResult(await walk(side, work, IN_DOCUMENTS), 'the first drive');
        expectResult(await walk(side, work, IN_RECORDS), 'the second');
        same(await firstPass(side, SITE_P), 'finished', 'finished now');
        same(expectResult(await sendPart(side, work, 1, [IN_RECORDS]), 'the last part resent'), last, 'the answer recorded then, not the state now');
      },
    },
    {
      name: 'refuses the same part number with a different digest, and the list starts again from part 0',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        expectResult(await sendPart(side, work, 1, [IN_RECORDS], { last: false }), 'part 1');
        expectRefusal(await sendPart(side, work, 1, [IN_OTHER_DRIVE], { last: false }), 'invalid_request', 'part 1 with other sources');
        expectRefusal(await sendPart(side, work, 2, []), 'invalid_request', 'part 2, now that the list was dropped');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS], { last: false }), 'invalid_request', 'the first part 1 is no resend now either');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS]), 'part 0, the last');
      },
    },
    {
      name: 'refuses a part 0 after the last part under the same revision, and leaves the list and its writes as they were',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendList(side, work, [IN_DOCUMENTS]), 'a whole list');
        expectRefusal(await sendPart(side, work, 0, [IN_DOCUMENTS, IN_RECORDS]), 'invalid_request', 'a second list under the same lease and revision');
        expectRefusal(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false, policyRevision: 0 }), 'invalid_request', 'or an older revision');
        expectResult(await walk(side, work, IN_DOCUMENTS), 'the first list\'s source still takes writes');
        expectRefusal(await walk(side, work, IN_RECORDS), 'invalid_request', 'and the refused list\'s doesn\'t');
      },
    },
    {
      name: 'refuses a new lease\'s write until its own list arrives, even though the earlier lease\'s list is stored, and a new lease or a clear leaves no list part behind',
      async run(side) {
        const first = await siteWork(side);
        expectResult(await sendList(side, first, [IN_DOCUMENTS]), 'the first lease\'s list');
        expectResult(await walk(side, first, IN_DOCUMENTS, { more: true }), 'a write under it');
        expectResult(await sendPart(side, first, 0, [IN_DOCUMENTS], { last: false, policyRevision: 2 }), 'part 0 of a newer list, which never ends');
        const second = await nextSiteWork(side);
        expectRefusal(await walk(side, second, IN_DOCUMENTS, { fromCursor: 'handle-1' }), 'invalid_request', 'the new lease, before its own list');
        expectRefusal(await sendPart(side, second, 1, [IN_RECORDS], { policyRevision: 2 }), 'invalid_request', 'the earlier lease\'s part 0 doesn\'t carry over');
        expectResult(await sendList(side, second, [IN_DOCUMENTS]), 'its own list');
        expectResult(await walk(side, second, IN_DOCUMENTS, { fromCursor: 'handle-1' }), 'then its writes');
        expectResult(await sendPart(side, second, 0, [IN_DOCUMENTS], { last: false, policyRevision: 2 }), 'part 0 of a newer list before a clear');
        expectResult(await call(side, 'clear', { contract: V, requestId: requestId(), target: SITE_P, requestedBy: ADMIN }), 'a rebuild');
        const third = await nextSiteWork(side);
        expectRefusal(await sendPart(side, third, 1, [IN_RECORDS], { policyRevision: 2 }), 'invalid_request', 'nothing from before the clear carries over');
        expectRefusal(await walk(side, third, IN_DOCUMENTS), 'invalid_request', 'no list, no write');
      },
    },
    {
      name: 'keeps one policy revision per list: part 1 under another revision than part 0 is refused and keeps nothing, and a part resent under another revision is not a resend',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false, policyRevision: 1 }), 'part 0 under revision 1');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS], { policyRevision: 2 }), 'invalid_request', 'part 1 under revision 2');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS], { policyRevision: 1 }), 'invalid_request', 'nothing was kept, so part 1 under revision 1 has no part 0');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false, policyRevision: 2 }), 'part 0 under revision 2 starts the list');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false, policyRevision: 3 }), 'the same part 0 under revision 3 is no resend: it starts the list again, under revision 3');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS], { policyRevision: 2 }), 'invalid_request', 'so part 1 under revision 2 no longer follows it');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false, policyRevision: 3 }), 'part 0 under revision 3');
        expectResult(await sendPart(side, work, 1, [IN_RECORDS], { policyRevision: 3 }), 'part 1 under revision 3, the last');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS], { policyRevision: 2 }), 'invalid_request', 'the last part under another revision is not its resend');
        expectResult(await walk(side, work, IN_RECORDS, { policyRevision: 3 }), 'a write under the list\'s revision');
      },
    },
    {
      name: 'refuses a write under another revision than its list and stores nothing; a part 0 under a newer revision reopens the list, and writes wait for its last part',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendList(side, work, [IN_DOCUMENTS, IN_RECORDS], 1), 'a list under revision 1');
        expectResult(await write(side, work, IN_DOCUMENTS, SITE_ITEMS), 'a write under revision 1');
        const held = await side.harness.vectors(SITE_P);
        expectRefusal(await write(side, work, IN_RECORDS, [RETENTION], { policyRevision: 2 }), 'invalid_request', 'a write under revision 2');
        same(await side.harness.vectors(SITE_P), held, 'nothing stored');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false, policyRevision: 2 }), 'part 0 under revision 2 reopens the list');
        expectRefusal(await write(side, work, IN_RECORDS, [RETENTION], { policyRevision: 1 }), 'invalid_request', 'a write under revision 1 while the new list arrives');
        expectRefusal(await write(side, work, IN_RECORDS, [RETENTION], { policyRevision: 2 }), 'invalid_request', 'and under revision 2');
        expectResult(await sendPart(side, work, 1, [IN_RECORDS], { policyRevision: 2 }), 'its last part');
        expectRefusal(await write(side, work, IN_RECORDS, [RETENTION], { policyRevision: 1 }), 'invalid_request', 'a write under revision 1 after it');
        expectRefusal(await sendPart(side, work, 0, [IN_DOCUMENTS], { policyRevision: 2 }), 'invalid_request', 'a part 0 under the same revision doesn\'t reopen it');
        expectResult(await write(side, work, IN_RECORDS, [RETENTION], { policyRevision: 2 }), 'a write under revision 2');
        same(await side.harness.vectors(SITE_P), held + 1, 'stored');
      },
    },
    {
      name: 'refuses a write before the list is whole, and one whose source is not on it, and stores nothing from either',
      async run(side) {
        const work = await siteWork(side);
        expectRefusal(await write(side, work, IN_DOCUMENTS, SITE_ITEMS), 'invalid_request', 'before any list');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        expectRefusal(await write(side, work, IN_DOCUMENTS, SITE_ITEMS), 'invalid_request', 'before the last part');
        expectResult(await sendPart(side, work, 1, [IN_RECORDS]), 'part 1, the last');
        expectRefusal(await write(side, work, IN_OTHER_DRIVE, SITE_ITEMS), 'invalid_request', 'a drive not on the list');
        same(await side.harness.vectors(SITE_P), 0, 'nothing stored');
        expectResult(await write(side, work, IN_DOCUMENTS, SITE_ITEMS), 'a drive on it');
      },
    },
    {
      name: 'keeps a first pass cut short by an ended hold running, and finishes it on the page that ends the last walk',
      async run(side) {
        const first = await siteWork(side);
        expectResult(await sendList(side, first, [IN_DOCUMENTS]), 'the list');
        expectResult(await walk(side, first, IN_DOCUMENTS, { more: true }), 'the first page');
        const second = await nextSiteWork(side);
        same(await firstPass(side, SITE_P), 'running', 'the walk is still open');
        same(expectResult(await sendList(side, second, [IN_DOCUMENTS]), 'the list again').firstPass, 'running', 'and the list says so');
        expectResult(await walk(side, second, IN_DOCUMENTS, { fromCursor: 'handle-1', more: false }), 'the page that ends it');
        same(await firstPass(side, SITE_P), 'finished', 'finished');
      },
    },
    {
      name: 'finishes the first pass when a list leaves out the one source still walking',
      async run(side) {
        const first = await siteWork(side);
        expectResult(await sendList(side, first, [IN_DOCUMENTS, IN_RECORDS]), 'two drives');
        expectResult(await walk(side, first, IN_DOCUMENTS), 'one walked');
        expectResult(await walk(side, first, IN_RECORDS, { more: true }), 'the other still walking');
        same(await firstPass(side, SITE_P), 'running', 'running');
        const second = await nextSiteWork(side);
        same(expectResult(await sendList(side, second, [IN_DOCUMENTS]), 'a list without it').firstPass, 'finished', 'the list that makes it true finishes it');
      },
    },
    {
      name: 'keeps a finished first pass finished when a new source appears, and a clear starts it again',
      async run(side) {
        const first = await siteWork(side);
        expectResult(await sendList(side, first, [IN_DOCUMENTS]), 'one drive');
        expectResult(await walk(side, first, IN_DOCUMENTS), 'walked');
        const second = await nextSiteWork(side);
        same(expectResult(await sendList(side, second, [IN_DOCUMENTS, IN_RECORDS]), 'a new drive').firstPass, 'finished', 'a new source is another walk, not a first pass');
        same(await firstPass(side, SITE_P), 'finished', 'status agrees');
        expectResult(await call(side, 'clear', { contract: V, requestId: requestId(), target: SITE_P, requestedBy: ADMIN }), 'a rebuild');
        same(await firstPass(side, SITE_P), 'running', 'a clear starts the first pass again');
        const third = await nextSiteWork(side);
        same(expectResult(await sendList(side, third, [IN_DOCUMENTS]), 'the list after the clear').firstPass, 'running', 'nothing walked since the clear');
      },
    },
    {
      name: 'takes a list of exactly 50,000 sources in 10 full parts, refuses a part 10 before storing anything, and the list then starts again from part 0',
      async run(side) {
        const drives = bulkDrives(LIMITS.sourcesPerList);
        const first = await siteWork(side);
        same(expectResult(await sendList(side, first, drives), 'the whole list in 10 parts').firstPass, 'running', 'taken, nothing walked');
        expectResult(await walk(side, first, drives[LIMITS.sourcesPerList - 1] as Source), 'a write for the 50,000th source');
        const second = await nextSiteWork(side);
        for (let part = 0; part < LIMITS.sourcePartsPerList; part += 1) {
          expectResult(await sendPart(side, second, part, drives.slice(part * LIMITS.sourcesPerPart, (part + 1) * LIMITS.sourcesPerPart), { last: false }), 'a full part, not the last');
        }
        expectRefusal(await sendPart(side, second, LIMITS.sourcePartsPerList, []), 'invalid_request', 'part 10');
        expectRefusal(await sendPart(side, second, 1, [IN_DOCUMENTS]), 'invalid_request', 'nothing kept, so part 1 has no part 0');
        expectRefusal(await walk(side, second, IN_DOCUMENTS), 'invalid_request', 'no list, no write');
        expectResult(await sendList(side, second, [IN_DOCUMENTS]), 'the list again from part 0');
        expectResult(await walk(side, second, IN_DOCUMENTS), 'and its write');
      },
    },
    {
      name: 'refuses the over-limit marker anywhere but on an empty part 0 that is the last, as invalid_request, and the list starts again from part 0',
      async run(side) {
        const work = await siteWork(side);
        expectRefusal(await sendPart(side, work, 0, [IN_DOCUMENTS], { overLimit: true }), 'invalid_request', 'the marker with sources on it');
        expectRefusal(await sendPart(side, work, 0, [], { last: false, overLimit: true }), 'invalid_request', 'the marker on a part that isn\'t the last');
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        expectRefusal(await sendPart(side, work, 1, [], { overLimit: true }), 'invalid_request', 'the marker on part 1');
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS]), 'invalid_request', 'the list was dropped');
        same(reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), SITE_P)?.lastError, null, 'a malformed marker is no over-limit error');
        expectResult(await sendList(side, work, [IN_DOCUMENTS]), 'the list from part 0');
        expectResult(await walk(side, work, IN_DOCUMENTS), 'and its write');
      },
    },
    {
      name: 'refuses the over-limit marker as source_list_over_limit: it stores no list and no receipt, keeps the stored list and the first pass, records the last error and no last success, takes no write under that lease, goes stale after three hours, and the next list under the limit syncs it again',
      async run(side) {
        const first = await siteWork(side);
        expectResult(await sendList(side, first, [IN_DOCUMENTS]), 'a list');
        expectResult(await walk(side, first, IN_DOCUMENTS), 'its walk');
        const at = await side.harness.now();
        same(await firstPass(side, SITE_P), 'finished', 'finished');
        const second = await nextSiteWork(side);
        expectRefusal(await sendPart(side, second, 0, [], { overLimit: true }), 'source_list_over_limit', 'the marker');
        expectRefusal(await sendPart(side, second, 0, [], { overLimit: true }), 'source_list_over_limit', 'sent again, it is no resend: no receipt was kept');
        expectRefusal(await sendPart(side, second, 1, [IN_RECORDS]), 'invalid_request', 'nothing kept for a part 1 to follow');
        const report = reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), SITE_P);
        same([report?.lastError, report?.lastSuccess, report?.firstPass], ['source_list_over_limit', at, 'finished'], 'the error recorded, the last success and the first pass as they were');
        expectRefusal(await walk(side, second, IN_DOCUMENTS, { fromCursor: 'handle-1' }), 'invalid_request', 'no write under that lease, even for a source on the stored list');
        same(signalStates(expectResult(await status(side, ADMIN_VIEW), 'status')).partitions_fresh, 'ok', 'not stale yet');
        await side.harness.advanceClock(LIMITS.health.staleHours * HOUR);
        same(signalStates(expectResult(await status(side, ADMIN_VIEW), 'status')).partitions_fresh, 'alert', 'stale three hours after its last success');
        const third = await nextSiteWork(side);
        expectResult(await sendList(side, third, [IN_DOCUMENTS]), 'a list back under the limit');
        expectResult(await walk(side, third, IN_DOCUMENTS, { fromCursor: 'handle-1' }), 'its write');
        const after = expectResult(await status(side, ADMIN_VIEW), 'status');
        same([reportFor(after, SITE_P)?.lastError, signalStates(after).partitions_fresh], [null, 'ok'], 'the error cleared by the success, and fresh again');
      },
    },
    {
      name: 'takes a part arriving at 289 seconds, refuses one arriving at 291 as source_list_late, and takes no write under that lease after it',
      async run(side) {
        const first = await siteWork(side);
        const due = await side.harness.now();
        expectResult(await sendPart(side, first, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        await side.harness.advanceClock(LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds - 1);
        expectResult(await sendPart(side, first, 1, [IN_RECORDS]), 'the last part, at 289 seconds');
        ensure((await secondsSince(side, due)) <= LIMITS.sourceListSeconds, 'committed by 300 seconds');
        expectResult(await walk(side, first, IN_RECORDS), 'the write after it');
        const second = await nextSiteWork(side);
        expectResult(await sendPart(side, second, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        await side.harness.advanceClock(LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds + 1);
        expectRefusal(await sendPart(side, second, 1, [IN_RECORDS]), 'source_list_late', 'the last part, at 291 seconds');
        expectRefusal(await sendPart(side, second, 0, [IN_DOCUMENTS]), 'source_list_late', 'and part 0 again');
        expectRefusal(await walk(side, second, IN_RECORDS, { fromCursor: 'handle-1' }), 'invalid_request', 'no write under that lease');
      },
    },
    {
      name: 'rolls back and refuses as source_list_late a part whose transaction is still open past 300 seconds, and takes one that commits at 300',
      async run(side) {
        const first = await siteWork(side);
        const due = await side.harness.now();
        expectResult(await sendPart(side, first, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        await side.harness.advanceClock(LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds - 1);
        await side.harness.moveClockDuringNextPart(LIMITS.sourcePartSeconds + 1);
        expectResult(await sendPart(side, first, 1, [IN_RECORDS]), 'a part arriving at 289 that commits at 300');
        ensure((await secondsSince(side, due)) <= LIMITS.sourceListSeconds, 'committed by 300 seconds');
        for (const drive of [IN_DOCUMENTS, IN_RECORDS]) expectResult(await walk(side, first, drive), 'a write under the list');
        const second = await nextSiteWork(side);
        const due2 = await side.harness.now();
        expectResult(await sendPart(side, second, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        await side.harness.advanceClock(LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds - 1);
        await side.harness.moveClockDuringNextPart(LIMITS.sourcePartSeconds + 2);
        expectRefusal(await sendPart(side, second, 1, [IN_RECORDS]), 'source_list_late', 'a part arriving at 289 still open at 301');
        ensure((await secondsSince(side, due2)) > LIMITS.sourceListSeconds, 'the clock did reach 301');
        expectRefusal(await walk(side, second, IN_RECORDS, { fromCursor: 'handle-1' }), 'invalid_request', 'it stored no part: no write under that lease');
        same(await firstPass(side, SITE_P), 'finished', 'and the stored list is the first lease\'s');
      },
    },
    {
      name: 'once the list is whole, refuses a late part 0 under a newer revision and changes nothing, and still answers the last part resent after 300 seconds',
      async run(side) {
        const work = await siteWork(side);
        const last = expectResult(await sendList(side, work, [IN_DOCUMENTS]), 'a whole list');
        await side.harness.advanceClock(LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds + 1);
        expectRefusal(await sendPart(side, work, 0, [IN_DOCUMENTS, IN_RECORDS], { policyRevision: 2 }), 'source_list_late', 'part 0 under revision 2, at 291 seconds');
        expectResult(await walk(side, work, IN_DOCUMENTS, { more: true }), 'the list and its writes under revision 1 stay');
        await side.harness.advanceClock(LIMITS.sourcePartSeconds);
        same(expectResult(await sendList(side, work, [IN_DOCUMENTS]), 'the last part resent at 301 seconds'), last, 'the answer it was given');
        expectResult(await walk(side, work, IN_DOCUMENTS, { fromCursor: 'handle-1' }), 'and the writes still go in');
      },
    },
    {
      name: 'refuses a part whose transaction runs past 10 seconds as unavailable, stores nothing, and takes its resend',
      async run(side) {
        const work = await siteWork(side);
        expectResult(await sendPart(side, work, 0, [IN_DOCUMENTS], { last: false }), 'part 0');
        await side.harness.stallNextPart();
        expectRefusal(await sendPart(side, work, 1, [IN_RECORDS]), 'unavailable', 'the last part, stalled');
        expectRefusal(await walk(side, work, IN_RECORDS), 'invalid_request', 'it stored nothing, so the list isn\'t whole');
        expectResult(await sendPart(side, work, 1, [IN_RECORDS]), 'the same part sent again');
        expectResult(await walk(side, work, IN_RECORDS), 'its write');
      },
    },
    {
      name: 'puts the over-limit marker through the same transaction limit and deadline as any part: a stalled marker is unavailable and records nothing, one arriving at 289 still open at 301 is source_list_late and records nothing, and one that commits at 300 is source_list_over_limit',
      async run(side) {
        const first = await siteWork(side);
        expectResult(await sendList(side, first, [IN_DOCUMENTS]), 'a list');
        expectResult(await walk(side, first, IN_DOCUMENTS), 'its walk');
        const lastError = async (): Promise<unknown> => reportFor(expectResult(await status(side, ADMIN_VIEW), 'status'), SITE_P)?.lastError;
        const second = await nextSiteWork(side);
        const due2 = await side.harness.now();
        await side.harness.stallNextPart();
        expectRefusal(await sendPart(side, second, 0, [], { overLimit: true }), 'unavailable', 'the marker, stalled');
        same(await lastError(), null, 'the stalled marker records no error');
        await side.harness.advanceClock(LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds - 1);
        await side.harness.moveClockDuringNextPart(LIMITS.sourcePartSeconds + 2);
        expectRefusal(await sendPart(side, second, 0, [], { overLimit: true }), 'source_list_late', 'the marker arriving at 289 still open at 301');
        ensure((await secondsSince(side, due2)) > LIMITS.sourceListSeconds, 'the clock did reach 301');
        same(await lastError(), null, 'the late marker records no error');
        const third = await nextSiteWork(side);
        const due3 = await side.harness.now();
        await side.harness.advanceClock(LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds - 1);
        await side.harness.moveClockDuringNextPart(LIMITS.sourcePartSeconds + 1);
        expectRefusal(await sendPart(side, third, 0, [], { overLimit: true }), 'source_list_over_limit', 'the marker arriving at 289 that commits at 300');
        ensure((await secondsSince(side, due3)) <= LIMITS.sourceListSeconds, 'committed by 300 seconds');
        same(await lastError(), 'source_list_over_limit', 'and the error recorded');
      },
    },
  ];
}
