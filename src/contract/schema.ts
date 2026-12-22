// Every call between m365-mcp and the index. m365-mcp makes every call and
// the index makes none back. The copy of m365-mcp that answers people makes
// find, forget, opt_in, stop, clear, clear_status, status, subject_runs and
// approve_subject_run. The sync copy makes due, sources, write,
// check_results, presence, pinned_list_lost, policy_revision and check_now. Each call says which copy
// makes it, in `by`, and the index answers it from no other.
//
// Every request and every answer carries `contract`, the version in
// version.ts. An answer is either a result, with `ok: true`, or a refusal,
// with `ok: false` and a code from refusals.ts. Objects are strict: a field the
// schema doesn't name is a problem, which is what keeps content out of the
// answers that must carry none.
//
// Times are UTC, ISO 8601, ending in Z. People are Entra object ids in
// lower-case GUID form. Site, folder, drive and item ids are opaque strings
// from Microsoft Graph; item ids for mail are immutable ids.
//
// An item is named by its partition, its source (the mail folder or drive it
// sits in) and its id, everywhere an item is named. An item id alone never
// selects an item: Graph addresses a file as /drives/{drive-id}/items/{item-id},
// and two drives of one site may hold the same item id.

import {
  arr,
  bool,
  fits,
  int,
  lit,
  nullable,
  obj,
  oneOf,
  problemsOf,
  str,
  variants,
  type Infer,
  type Shape,
} from './shape';
import { CALL_REFUSAL_CODES, CALL_REFUSALS, FORGET_REASONS, type CallRefusalCode } from './refusals';
import { VERSION_PATTERN } from './version';

/** Ceilings the contract fixes. Both sides enforce them. */
export const LIMITS = {
  /** Longest question, in characters. Longer is `question_too_long`. */
  questionChars: 1500,
  /** Mailboxes one question may search: the asker's own. */
  mailboxesPerFind: 1,
  /** Sites one question may search. More is `too_many_partitions`. */
  sitesPerFind: 50,
  /** Most candidates find returns. */
  candidates: 50,
  /** Questions per person in a window, across all their keys. */
  findsPerPersonWindow: 30,
  windowSeconds: 600,
  /** Questions per person in a day. */
  findsPerPersonDay: 300,
  /** A find running longer is cancelled with `deadline`. */
  findSeconds: 10,
  /** Most items in one write or one check_results. */
  batchItems: 20,
  /**
   * Most items one due's list to check names. m365-mcp answers the list in as
   * many check_results calls as it needs, each of at most batchItems, all under
   * the one lease. 200 in each hold is 21,600 inside the recheck age, above a
   * 20,000-item mailbox.
   */
  checkItems: 200,
  /** Most items in one forget. */
  forgetItems: 50,
  /** Most items one check_now names. m365-mcp splits a longer ask into as many calls as it needs. */
  checkNowItems: 200,
  /** A cursor handle stays usable this long after its successor is first used. */
  cursorGraceDays: 8,
  /** How long due holds a partition for the m365-mcp it handed it to. */
  holdSeconds: 600,
  /** An item is handed out for checking once its confirmation is this old. */
  recheckHours: 18,
  /** An item not confirmed for this long is deleted, and never returned by find before that. */
  confirmHours: 24,
  /** Most partitions one due names as having an ended grant. */
  endedGrants: 10_000,
  /** Most library column values sent with one file. */
  columnsPerItem: 20,
  /** Most folders or drives in one part of a source list. */
  sourcesPerPart: 5000,
  /** Most folders or drives in a whole source list. A partition with more sends the over-limit marker. */
  sourcesPerList: 50_000,
  /** Most parts in a whole source list. A part numbered this or higher is `invalid_request`. */
  sourcePartsPerList: 10,
  /** The list's last part must commit within this long of due handing out the work: half the hold. */
  sourceListSeconds: 300,
  /** The index commits each part within this long, or rolls it back and answers `unavailable`. */
  sourcePartSeconds: 10,
  /** Most items one presence check asks about. */
  presenceItems: 20,
  /** A partition's work is marked due a presence check once its last check is this old. */
  presenceEveryDays: 7,
  /** The items a presence check picks changed at least this long ago... */
  presenceChangedAfterHours: 1,
  /** ...and at most this long ago. */
  presenceChangedWithinDays: 30,
  /** The status job's limits, which status reports against. */
  health: {
    /** m365-mcp has not asked what is due for this long. */
    syncQuietMinutes: 30,
    /** A partition that is on, with a grant that hasn't ended, has had no success for this long. */
    staleHours: 3,
    /** The last clearing drill is older than this, or failed. */
    clearingDrillDays: 35,
    /** The last restore drill is older than this, or failed. */
    restoreDrillDays: 100,
    /** A partition's last presence check is older than this... */
    presenceCheckDays: 8,
    /** ...or found more than this many items missing. */
    presenceMissing: 1,
  },
} as const;

// Building blocks.

const Version = str({ max: 20, pattern: VERSION_PATTERN });
const TIME_PREFIX = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/;
const TIME_FRACTION = /^\.\d{1,3}$/;
/** UTC, ISO 8601, to the second or the millisecond, ending in Z. */
export const Time: Shape<string> = {
  check(value, path, problems) {
    const text = typeof value === 'string' ? value : '';
    const fraction = text.slice(19, -1);
    const ok =
      text.length <= 24 &&
      TIME_PREFIX.test(text) &&
      text.endsWith('Z') &&
      (fraction === '' || TIME_FRACTION.test(fraction)) &&
      !Number.isNaN(Date.parse(text));
    if (!ok) problems.push(`${path}: expected a UTC time`);
  },
};
export const ObjectId = str({ max: 36, pattern: /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/ });
const SiteId = str({ max: 512 });
const ItemId = str({ max: 1024 });
const ContainerId = str({ max: 1024 });
export const RequestId = str({ min: 8, max: 128, pattern: /^[A-Za-z0-9._:-]+$/ });
const TagNumber = int({ min: 1 });
const RecordNumber = int({ min: 1 });
const Count = int({ min: 0 });
/** A keyed digest made by m365-mcp with a secret only it holds. Opaque to the index. */
const Digest = str({ min: 16, max: 128, pattern: /^[A-Za-z0-9_-]+$/ });
/** A code from the side that recorded it, such as a partition's last error. Never free text. */
const ErrorCode = str({ max: 64, pattern: /^[a-z0-9_.]+$/ });

/**
 * One version of the tag list, named by the number the index gave it and the
 * digest of its content together. Two versions can share a digest, when the
 * list goes back to what it was, so a digest alone never names a version.
 */
export const TagVersion = obj({ number: int({ min: 1 }), digest: Digest });
export type TagVersion = Infer<typeof TagVersion>;

export function sameVersion(a: TagVersion | null | undefined, b: TagVersion | null | undefined): boolean {
  if (a === null || a === undefined || b === null || b === undefined) return (a ?? null) === (b ?? null);
  return a.number === b.number && a.digest === b.digest;
}

/** The type that marks a tag list entry as a subject, which the model may tag files with once its run is approved. */
export const SUBJECT_TYPE = 'subject';

export const PartitionRef = variants('kind', {
  mailbox: obj({ kind: lit('mailbox'), owner: ObjectId }),
  site: obj({ kind: lit('site'), site: SiteId }),
});
export type PartitionRef = Infer<typeof PartitionRef>;

/**
 * One mail folder of a mailbox, or one drive of a site: `mail_folder` only
 * under a mailbox, `drive` only under a site. Anything else is
 * `invalid_request`.
 */
export const Source = variants('kind', {
  mail_folder: obj({ kind: lit('mail_folder'), folderId: ContainerId }),
  drive: obj({ kind: lit('drive'), driveId: ContainerId }),
});
export type Source = Infer<typeof Source>;

/** True when the source is the kind the partition holds. */
export function sourceFits(partition: PartitionRef, source: Source): boolean {
  return (partition.kind === 'mailbox') === (source.kind === 'mail_folder');
}

/** What a stop or a clear covers: one mailbox, one site, or the whole firm. */
export const Target = variants('kind', {
  mailbox: obj({ kind: lit('mailbox'), owner: ObjectId }),
  site: obj({ kind: lit('site'), site: SiteId }),
  firm: obj({ kind: lit('firm') }),
});
export type Target = Infer<typeof Target>;

/** Who asked, for the control record. A system is one of the firm's own, by its credential id. */
export const Requester = obj({ kind: oneOf(['person', 'administrator', 'system'] as const), id: str({ max: 256 }) });
export type Requester = Infer<typeof Requester>;

// Refusals.

export interface Refusal {
  contract: string;
  ok: false;
  /**
   * `newest` is on `tag_list_stale` and nothing else: the newest tag list
   * version the index holds, or null when it holds none.
   */
  refusal: { code: CallRefusalCode; kind: 'refused' | 'try_again'; retryAfterSeconds?: number; newest?: TagVersion | null };
}

function refusalShape(allowed: readonly CallRefusalCode[]): Shape<Refusal> {
  const inner = obj(
    {
      contract: Version,
      ok: lit(false),
      refusal: obj(
        { code: oneOf(CALL_REFUSAL_CODES), kind: oneOf(['refused', 'try_again'] as const) },
        { retryAfterSeconds: int({ min: 0, max: 86_400 }), newest: nullable(TagVersion) },
      ),
    },
  );
  const codes = new Set<string>(allowed);
  return {
    check(value, path, problems) {
      const before = problems.length;
      inner.check(value, path, problems);
      if (problems.length > before || !fits(inner, value)) return;
      const { code, kind } = value.refusal;
      if (!codes.has(code)) problems.push(`${path}.refusal.code: not a refusal this call can give`);
      if (CALL_REFUSALS.get(code)?.kind !== kind) problems.push(`${path}.refusal.kind: does not match the code`);
      if ((code === 'tag_list_stale') !== ('newest' in value.refusal)) problems.push(`${path}.refusal.newest: only and always on tag_list_stale`);
    },
  };
}

const ANY_CALL: readonly CallRefusalCode[] = ['version_unsupported', 'invalid_request', 'unavailable', 'throttled'];

// Index side.

/**
 * Whether a partition's first pass has finished: every source on the newest
 * list m365-mcp sent has been walked from the start once. `running` until
 * then, including before any list has arrived.
 */
export const FIRST_PASS_STATES = ['running', 'finished'] as const;
export type FirstPass = (typeof FIRST_PASS_STATES)[number];
const FirstPassState = oneOf(FIRST_PASS_STATES);

const DateRange = obj({}, { from: Time, to: Time });

export const FindRequest = obj(
  {
    contract: Version,
    /** The person asking. The index counts its limits against them. */
    person: ObjectId,
    /** Never logged, by either side. Longer than LIMITS.questionChars is `question_too_long`. */
    question: str(),
    /**
     * Built by m365-mcp from the authenticated session; a caller can narrow it
     * and never name a partition. At most the person's own mailbox and
     * LIMITS.sitesPerFind sites.
     */
    partitions: arr(PartitionRef, { min: 1 }),
  },
  {
    /** On the item's date, inclusive at both ends. */
    dates: DateRange,
    /** Tags recognized in the question. Items carrying one move up. */
    boostTags: arr(TagNumber, { min: 1 }),
    /** Tags the agent named. Items carrying one come first and are marked tagMatch; the rest follow, marked false. */
    filterTags: arr(TagNumber, { min: 1 }),
  },
);
export type FindRequest = Infer<typeof FindRequest>;

const Candidate = obj(
  {
    partition: PartitionRef,
    /** Where the index placed the item. m365-mcp re-reads it there. */
    source: Source,
    itemId: ItemId,
    chunk: Count,
    rank: int({ min: 1 }),
  },
  { tagMatch: bool() },
);

const HOUR_MS = 3_600_000;

/** The time rounded down to the hour, as find gives a site's last success. */
export function toHour(time: string): string {
  const ms = Date.parse(time);
  return new Date(ms - (((ms % HOUR_MS) + HOUR_MS) % HOUR_MS)).toISOString();
}

const PartitionReportFields = obj(
  {
    partition: PartitionRef,
    /** False when the partition was skipped: clearing, stopped, or never indexed. */
    searched: bool(),
    /**
     * The partition's last successful sync, for age in every answer. A
     * mailbox's as it was recorded; a site's rounded down to the hour, since
     * how long a site's pass ran says how many files it has.
     */
    lastSuccess: nullable(Time),
  },
  {
    /**
     * A mailbox's coverage, as status gives it to the owner: a whole percent,
     * rounded down, null before anything readable has been sent. Never the
     * counts behind it. On every mailbox, and never on a site, whoever asks:
     * anything counted over a site's files goes only to an administrator,
     * through status. Null on a mailbox that wasn't searched.
     */
    coverage: nullable(int({ min: 0, max: 100 })),
    /** On exactly the partitions coverage goes on. `running` on a mailbox that wasn't searched. */
    firstPass: FirstPassState,
  },
);

/** One partition's report on find: coverage and first-pass state on a mailbox and only there, a site's age to the hour. */
const PartitionReport: Shape<Infer<typeof PartitionReportFields>> = {
  check(value, path, problems) {
    const before = problems.length;
    PartitionReportFields.check(value, path, problems);
    if (problems.length > before || !fits(PartitionReportFields, value)) return;
    const mailbox = value.partition.kind === 'mailbox';
    if (mailbox !== ('coverage' in value)) problems.push(`${path}.coverage: on a mailbox, and never on a site`);
    if (mailbox !== ('firstPass' in value)) problems.push(`${path}.firstPass: on a mailbox, and never on a site`);
    if (!mailbox && value.lastSuccess !== null && Date.parse(value.lastSuccess) % HOUR_MS !== 0) {
      problems.push(`${path}.lastSuccess: a site's is to the hour`);
    }
  },
};

export const FindResult = obj({
  contract: Version,
  ok: lit(true),
  /** Best first; rank 1, 2, 3 and so on. At most LIMITS.candidates. */
  candidates: arr(Candidate, { max: LIMITS.candidates }),
  /** One for each partition in the request, in the request's order. */
  partitions: arr(PartitionReport),
});
export type FindResult = Infer<typeof FindResult>;

export const ForgetRequest = obj({
  contract: Version,
  partition: PartitionRef,
  /**
   * The source and id as the candidate named them. `not_in_own_mailbox` only
   * for a mailbox partition. Forgetting an item in one source leaves an item
   * with the same id in another.
   */
  items: arr(obj({ source: Source, itemId: ItemId, reason: oneOf(FORGET_REASONS) }), { min: 1, max: LIMITS.forgetItems }),
});
export type ForgetRequest = Infer<typeof ForgetRequest>;

export const ForgetResult = obj({ contract: Version, ok: lit(true), forgotten: Count });
export type ForgetResult = Infer<typeof ForgetResult>;

export const OptInRequest = obj({
  contract: Version,
  /** Sending the same id again returns the first answer, entry or refusal. */
  requestId: RequestId,
  /** `site_added` only for a site. */
  kind: oneOf(['opt_in', 'renewal', 'site_added'] as const),
  target: PartitionRef,
  /** The newest control record entry when the person agreed. 0 when the record was empty. */
  seenRecord: Count,
  requestedBy: Requester,
});
export type OptInRequest = Infer<typeof OptInRequest>;

export const OptInResult = obj({
  contract: Version,
  ok: lit(true),
  requestId: RequestId,
  /** This opt-in's own number in the control record. The grant carries it. */
  record: RecordNumber,
});
export type OptInResult = Infer<typeof OptInResult>;

export const StopRequest = obj({ contract: Version, requestId: RequestId, target: Target, requestedBy: Requester });
export type StopRequest = Infer<typeof StopRequest>;

/** Clear and rebuild. A stop is the other kind of clear. */
export const ClearRequest = obj({ contract: Version, requestId: RequestId, target: Target, requestedBy: Requester });
export type ClearRequest = Infer<typeof ClearRequest>;

export const ClearStatusRequest = obj({ contract: Version, clearId: str({ max: 128 }) });
export type ClearStatusRequest = Infer<typeof ClearStatusRequest>;

/** The answer to stop, clear and clear_status. */
export const ClearStatus = obj({
  contract: Version,
  ok: lit(true),
  clearId: str({ max: 128 }),
  requestId: RequestId,
  kind: oneOf(['stop', 'rebuild'] as const),
  target: Target,
  /**
   * `done` only once the control record entry is written and read back, and
   * the count is zero. `unfinished` when the entry could not be written: the
   * target stays hidden and empty, and the clear is retried.
   */
  state: oneOf(['in_progress', 'done', 'unfinished'] as const),
  /** The clear's number in the control record, once written. */
  record: nullable(RecordNumber),
  /** Rows the target held when the clear began, and holds now. */
  countBefore: Count,
  countAfter: nullable(Count),
  /** When the last backup that still holds the data expires. */
  backupExpiresAt: nullable(Time),
});
export type ClearStatus = Infer<typeof ClearStatus>;

// Status, for the console. Only the copy of m365-mcp that answers people asks.

/**
 * Who the console is showing: a person, who sees only their own mailbox, or
 * an administrator, who sees every site in full and, for each mailbox, only
 * its age and last error.
 */
export const Viewer = variants('kind', {
  person: obj({ kind: lit('person'), person: ObjectId }),
  administrator: obj({ kind: lit('administrator'), id: str({ max: 256 }) }),
});
export type Viewer = Infer<typeof Viewer>;

export const StatusRequest = obj({ contract: Version, viewer: Viewer });
export type StatusRequest = Infer<typeof StatusRequest>;

/** The signals the status job checks, in the order status reports them. */
export const HEALTH_SIGNALS = ['sync_requests', 'partitions_fresh', 'clearing_drill', 'restore_drill', 'presence_check'] as const;
export type HealthSignal = (typeof HEALTH_SIGNALS)[number];

const PartitionStatusFields = obj(
  {
    partition: PartitionRef,
    lastSuccess: nullable(Time),
    /** The code the partition's last failed sync recorded, cleared by its next success. */
    lastError: nullable(ErrorCode),
  },
  {
    /**
     * Whole percent, rounded down: items stored over items stored, items
     * m365-mcp could not read and items over the size limit. Items with no
     * text are counted apart and left out. Null before any of those has been
     * sent. Never the counts behind it. Only on a person's own mailbox, and on
     * a site for an administrator; never on a mailbox for an administrator.
     */
    coverage: nullable(int({ min: 0, max: 100 })),
    /** On exactly the partitions coverage goes on, and nowhere else. */
    firstPass: FirstPassState,
    /**
     * On a site whose approximate index isn't in the database's memory yet,
     * after a restart, a failover or a new build, and nowhere else. While any
     * site has it, find answers sites_loading for a question over sites.
     */
    indexLoading: lit(true),
  },
);

/** One partition on status: indexLoading on a site and never on a mailbox. */
const PartitionStatus: Shape<Infer<typeof PartitionStatusFields>> = {
  check(value, path, problems) {
    const before = problems.length;
    PartitionStatusFields.check(value, path, problems);
    if (problems.length > before || !fits(PartitionStatusFields, value)) return;
    if (value.partition.kind === 'mailbox' && 'indexLoading' in value) problems.push(`${path}.indexLoading: on a site, and never on a mailbox`);
  },
};

const SignalState = obj({
  signal: oneOf(HEALTH_SIGNALS),
  /** `alert` when the signal is outside its limit in LIMITS.health. */
  state: oneOf(['ok', 'alert'] as const),
  /** When the evidence was last recorded: the last ask, drill or check. Null when it never was. */
  at: nullable(Time),
});

export const StatusResult = obj(
  {
    contract: Version,
    ok: lit(true),
    /** Each partition that is on and the viewer may see: a person's own mailbox, or every partition for an administrator. */
    partitions: arr(PartitionStatus),
    /**
     * The number of the newest control record entry the index has applied,
     * whoever added it: m365-mcp, or the index itself for a partition 14 days
     * without a sync. 0 when the record is empty. Never past the record's end.
     * The console reads it when it shows the opt-in screen, and that screen's
     * opt-in carries it as `seenRecord` (7.9 rule 2). The same for every viewer.
     */
    newestRecord: Count,
  },
  {
    /** For an administrator only: one for each of HEALTH_SIGNALS, in that order. */
    signals: arr(SignalState),
  },
);
export type StatusResult = Infer<typeof StatusResult>;

// Subject runs. A new entry of type subject waits for an administrator's
// approval before the model runs over every file already indexed. The index
// holds only numbers: the console asks m365-mcp for the names as the
// administrator, so they see only the subjects they can open.

export const SubjectRunsRequest = obj({ contract: Version });
export type SubjectRunsRequest = Infer<typeof SubjectRunsRequest>;

const SubjectRun = obj({
  tag: TagNumber,
  /** The tag list version the subject arrived in. */
  arrivedIn: TagVersion,
  /** `approved` waits for the next nightly start; `running` has started and not finished. Finished runs aren't listed. */
  state: oneOf(['awaiting_approval', 'approved', 'running'] as const),
  /** Files indexed now that the run would cover. */
  files: Count,
  /** Estimated price, in millionths of the model budget's currency. Null when no price is set. */
  estimate: nullable(Count),
  /** Who approved it and when. Null until approved. */
  approval: nullable(obj({ by: Requester, at: Time })),
});
export type SubjectRun = Infer<typeof SubjectRun>;

export const SubjectRunsResult = obj({ contract: Version, ok: lit(true), runs: arr(SubjectRun) });
export type SubjectRunsResult = Infer<typeof SubjectRunsResult>;

export const ApproveSubjectRunRequest = obj({
  contract: Version,
  /** Sending the same id again returns the first answer. */
  requestId: RequestId,
  tag: TagNumber,
  /** An administrator; anyone else is `invalid_request`. */
  approvedBy: Requester,
});
export type ApproveSubjectRunRequest = Infer<typeof ApproveSubjectRunRequest>;

/** The run as it stands after the approval. A run already approved keeps its first approval. */
export const ApproveSubjectRunResult = obj({ contract: Version, ok: lit(true), requestId: RequestId, run: SubjectRun });
export type ApproveSubjectRunResult = Infer<typeof ApproveSubjectRunResult>;

// Sync, called by m365-mcp's sync loop. m365-mcp reads every change itself, as
// the grant's owner, and sends it here. The index decides what is due;
// m365-mcp decides what may be read.

/** One handing out of a partition by due: an opaque value the index issued. */
const Lease = str({ min: 1, max: 128 });

/** One folder or drive's place in its change feed: an opaque handle m365-mcp issued. */
const CursorHandle = str({ max: 256 });

/** A tag list entry, as the grant's holder can open it. The index matches names and stores only the number. */
const TagEntry = obj({
  number: TagNumber,
  name: str({ max: 256 }),
  otherNames: arr(str({ max: 256 })),
  type: str({ max: 64 }),
  description: str({ min: 0, max: 1024 }),
});

/**
 * The tag list sent with every write: the version its items are tagged
 * under, and only the entries the grant's holder can open. In a pinned walk
 * the version is the pinned one, always. Otherwise it is the newest the index
 * holds, or null on a write that carries a list update, whose items are
 * tagged under the version the update comes to.
 */
const TagList = obj({ version: nullable(TagVersion), entries: arr(TagEntry) });

/**
 * A new version of the whole list, read by the sync copy with its own
 * identity after the work it rides on was handed out. It names no entry: the
 * index compares versions by digest and stores only numbers.
 */
const ListUpdate = obj({
  /** A digest of the whole list. It names the content, not a version. */
  digest: Digest,
  /** The version it replaces: the last one the index accepted from m365-mcp, or null when it never accepted one. */
  replaces: nullable(TagVersion),
  /** Every number on the list, once each, with its type and a digest of its name and other names. */
  entries: arr(obj({ number: TagNumber, type: str({ max: 64 }), namesDigest: Digest })),
});

/** An item named by its source and id, everywhere the index asks about one. */
const ItemRef = obj({ source: Source, itemId: ItemId });
export type ItemRef = Infer<typeof ItemRef>;

export const DueRequest = obj({
  contract: Version,
  /** m365-mcp's policy revision now. A rise starts a check pass at once. */
  policyRevision: Count,
  /**
   * Every partition whose grant has ended, as m365-mcp holds them now: the
   * whole list each time, so one not named again is no longer ended. They
   * don't count as stale, and their items still expire by age.
   */
  endedGrants: arr(PartitionRef, { max: LIMITS.endedGrants }),
});
export type DueRequest = Infer<typeof DueRequest>;

/** One partition's work, held for this m365-mcp until `heldUntil`. */
const Work = obj({
  partition: PartitionRef,
  /** Every write and check result for this work carries it back. A clear changes it. */
  epoch: int({ min: 1 }),
  /**
   * The control record number of the opt-in behind the target. m365-mcp sends
   * nothing unless its own live grant carries the same number.
   */
  optInRecord: RecordNumber,
  /** The handle stored for each folder or drive. One not listed is walked from the start. */
  cursors: arr(obj({ source: Source, cursor: CursorHandle })),
  /**
   * Items whose confirmation is due, each by source and id: those check_now
   * asked about first, then the rest, each oldest confirmation first. At most
   * LIMITS.checkItems, answered in check_results calls of at most
   * LIMITS.batchItems under this lease.
   */
  check: arr(ItemRef, { max: LIMITS.checkItems }),
  /**
   * Null for ordinary work. For a nightly pass or a subject run, the tag list
   * version the walk is pinned to: the work lists no cursors, so every source
   * is walked from the start, and every write in it carries exactly this
   * version. m365-mcp keeps that version's list until the walk ends, or calls
   * pinned_list_lost when it can't.
   */
  pinned: nullable(TagVersion),
  /** True when the partition is due its weekly presence check, which m365-mcp answers with presence. */
  presenceCheck: bool(),
  /**
   * This handing out. Every write and check result for the work carries it
   * back, and is refused with `lease_lost` once the hold has ended or the
   * partition has been handed out again, whichever comes first.
   */
  lease: Lease,
  /** No other call to due is handed this partition before then, and no write or check result under this lease is taken after it. */
  heldUntil: Time,
});

export const DueResult = obj({
  contract: Version,
  ok: lit(true),
  /** Null when nothing is due. A target that is stopped or being cleared is never handed out. */
  work: nullable(Work),
});
export type DueResult = Infer<typeof DueResult>;

/** Why m365-mcp could read about an item but send no text for it. Never a policy refusal. */
export const WITHOUT_TEXT_REASONS = ['no_text', 'too_large', 'unreadable'] as const;
export type WithoutTextReason = (typeof WITHOUT_TEXT_REASONS)[number];

/**
 * A changed item that policy now refuses is sent as removed, exactly like a
 * deletion. Nothing is ever sent for an item policy refuses: not its text,
 * its column text, or a reason.
 */
const WriteItem = variants('change', {
  changed: obj(
    {
      change: lit('changed'),
      itemId: ItemId,
      /** Changes whenever the text does. Same version, same chunks. */
      contentVersion: str({ max: 256 }),
      itemDate: Time,
      /** For matching tag names. Never stored by the index. */
      names: obj({}, { title: str({ min: 0 }), subject: str({ min: 0 }), path: str({ min: 0 }) }),
      /** Clean text, cut the same way as the live read. Numbered 0, 1, 2 and so on. */
      chunks: arr(obj({ number: Count, text: str({ min: 1 }) })),
    },
    {
      /**
       * Files only: the text of the library columns an administrator named
       * as holding a client, deal or subject. Each value that equals an
       * entry's name or other name, ignoring case and extra spaces, gives
       * that tag. Used for matching and never stored. On mail it is
       * `invalid_request`.
       */
      columns: arr(str({ min: 0, max: 1024 }), { max: LIMITS.columnsPerItem }),
    },
  ),
  /**
   * An item m365-mcp could read about and send no text for. It replaces
   * whatever the index held for the item, and is counted for coverage by its
   * reason: `no_text` apart, the other two against it.
   */
  without_text: obj({
    change: lit('without_text'),
    itemId: ItemId,
    contentVersion: str({ max: 256 }),
    itemDate: Time,
    reason: oneOf(WITHOUT_TEXT_REASONS),
  }),
  removed: obj({ change: lit('removed'), itemId: ItemId }),
});

/** What every sync message after due carries back: the work it belongs to. */
const WorkFields = {
  contract: Version,
  partition: PartitionRef,
  /** As due handed it out. */
  epoch: int({ min: 1 }),
  /** The opt-in number of m365-mcp's grant, which due's matched. */
  optInRecord: RecordNumber,
  /** As due handed it out. Only the current lease, before its hold ends, is taken. */
  lease: Lease,
  policyRevision: Count,
};

/**
 * One part of the partition's whole list of sources: every folder or drive
 * m365-mcp walks for it after policy, each once. Sent after due hands out the
 * work and before its first write, every time, in parts of at most
 * LIMITS.sourcesPerPart numbered from 0, the last marked `last`. A partition
 * with nothing to walk sends one part: part 0, last, with no sources.
 *
 * The index keeps the parts under the work's lease and, beside them, a
 * receipt: the list's policy revision (the one part 0 carried), the last part
 * it accepted, that part's digest and the answer it gave. A part the same as
 * the receipt's is a resend and gets that answer again, after the last part as
 * before it. Part 0 starts the list again while it isn't whole. Any other part
 * must be the one after the receipt's, under the list's revision. Anything
 * else, or a source named twice in the list or of the wrong kind, is
 * `invalid_request`: before the last part it drops the parts kept and the
 * receipt, after it it changes nothing. After the last part, a part 0 under a
 * higher revision than the list's opens a new list, and writes wait for its
 * last part. The last part replaces the stored list in one step.
 *
 * The whole list is at most LIMITS.sourcesPerList in LIMITS.sourcePartsPerList
 * parts, and must be whole within LIMITS.sourceListSeconds of due handing out
 * the work. A part numbered LIMITS.sourcePartsPerList or higher, or one that
 * would take the list past LIMITS.sourcesPerList, is `invalid_request` before
 * anything is stored. A part arriving later than LIMITS.sourceListSeconds -
 * LIMITS.sourcePartSeconds, or whose transaction would commit after
 * LIMITS.sourceListSeconds, is `source_list_late`, unless it is the resend of
 * a list already whole. The index commits a part within
 * LIMITS.sourcePartSeconds or answers `unavailable`, and m365-mcp sends the
 * same part again at once.
 *
 * A partition with more than LIMITS.sourcesPerList sources after policy sends
 * one part: part 0, last, `overLimit`, no sources. The index refuses it with
 * `source_list_over_limit` and records that as the partition's last error.
 * `overLimit` with sources, or on any other part, is `invalid_request`.
 * Either refusal, like any other, drops the parts kept and the receipt before
 * the last part, and changes nothing after it.
 */
export const SourcesRequest = obj({
  ...WorkFields,
  part: Count,
  last: bool(),
  /** True only on the one empty last part 0 a partition over LIMITS.sourcesPerList sends. */
  overLimit: bool(),
  sources: arr(Source, { max: LIMITS.sourcesPerPart }),
});
export type SourcesRequest = Infer<typeof SourcesRequest>;

export const SourcesResult = obj(
  {
    contract: Version,
    ok: lit(true),
    /** The part taken. */
    part: Count,
  },
  {
    /** On the last part, and only then: the partition's first-pass state once the list is stored. */
    firstPass: FirstPassState,
  },
);
export type SourcesResult = Infer<typeof SourcesResult>;

export const WriteRequest = obj({
  ...WorkFields,
  /**
   * The folder or drive every item in this write came from. It must be on
   * the list this work's lease sent whole, under this write's policy
   * revision; a write before that list is whole, under another revision, or
   * for a source not on it is `invalid_request` and stores nothing.
   */
  source: Source,
  /** The handle this page was read from, or null for the first page of a walk from the start. */
  fromCursor: nullable(CursorHandle),
  /** The handle to store for the source. Saved in the same transaction as the items. */
  cursor: CursorHandle,
  /**
   * True when the feed has more waiting now. A walk from the start that ends
   * with false deletes everything in the source the walk did not send.
   */
  more: bool(),
  /** Null only when the firm keeps no tag list, which the index takes only while it holds no version. */
  tags: nullable(TagList),
  items: arr(WriteItem, { max: LIMITS.batchItems }),
},
{
  /**
   * The list changed since the version the index last accepted. Sent on the
   * first write of the work, before any other write. The index looks at it
   * only once the write has passed the partition, epoch, opt-in and lease
   * checks, and checks it against the newest version it holds: the same
   * digest is a resend; replacing the newest by number and digest both is a
   * new version; anything else is `tag_list_stale` and nothing in the write
   * is stored. `unavailable` when the index can't give the number now.
   */
  listUpdate: ListUpdate,
});
export type WriteRequest = Infer<typeof WriteRequest>;

export const WriteResult = obj(
  {
    contract: Version,
    ok: lit(true),
    /** Items stored or replaced. */
    written: Count,
    /** Items deleted, by removal or by the end of a walk from the start. */
    removed: Count,
  },
  {
    /** On a write that carried a list update, and only then: the version the update now is. */
    tagList: TagVersion,
  },
);
export type WriteResult = Infer<typeof WriteResult>;

export const CheckResultsRequest = obj({
  ...WorkFields,
  /** When m365-mcp checked. A time after the index's own clock counts as the index's clock. */
  confirmedAt: Time,
  /**
   * One answer for each of up to LIMITS.batchItems items due handed out, by
   * the source and id it named. A list longer than that goes in several calls
   * under the same lease, each item in one of them. An item not in that source
   * is `removed` for it, even when an item with the same id sits in another.
   * No content, by construction.
   */
  items: arr(obj({ source: Source, itemId: ItemId, outcome: oneOf(['allowed', 'removed', 'try_again'] as const) }), { min: 1, max: LIMITS.batchItems }),
});
export type CheckResultsRequest = Infer<typeof CheckResultsRequest>;

export const CheckResultsResult = obj({
  contract: Version,
  ok: lit(true),
  /** Items held under the named source whose confirmation moved. */
  confirmed: Count,
  removed: Count,
});
export type CheckResultsResult = Infer<typeof CheckResultsResult>;

export const PresenceRequest = obj({
  ...WorkFields,
  /**
   * The items m365-mcp picked for the weekly presence check: up to
   * LIMITS.presenceItems that changed between LIMITS.presenceChangedAfterHours
   * and LIMITS.presenceChangedWithinDays ago and that policy allows, fewer if
   * there aren't that many. Items it couldn't get text from are left out, so
   * they never count as missing.
   */
  items: arr(ItemRef, { max: LIMITS.presenceItems }),
});
export type PresenceRequest = Infer<typeof PresenceRequest>;

export const PresenceResult = obj({
  contract: Version,
  ok: lit(true),
  /** The items asked about that the index stores, under the source named, in the order asked. The index keeps the date and how many were missing. */
  stored: arr(ItemRef, { max: LIMITS.presenceItems }),
});
export type PresenceResult = Infer<typeof PresenceResult>;

export const PinnedListLostRequest = obj({
  ...WorkFields,
  /**
   * The version the work was pinned to. m365-mcp no longer holds that
   * version's list and can't read it back, so the walk pinned to it is cut
   * short and covers nothing. When no walk is pinned to it, nothing changes.
   */
  pinned: TagVersion,
});
export type PinnedListLostRequest = Infer<typeof PinnedListLostRequest>;

export const PinnedListLostResult = obj({ contract: Version, ok: lit(true) });
export type PinnedListLostResult = Infer<typeof PinnedListLostResult>;

export const PolicyRevisionRequest = obj({
  contract: Version,
  /** Rises whenever the allow-list, deny-list, blocked labels or a grant owner's own rules change. */
  revision: Count,
});
export type PolicyRevisionRequest = Infer<typeof PolicyRevisionRequest>;

export const PolicyRevisionResult = obj({
  contract: Version,
  ok: lit(true),
  /** The highest revision the index has been sent. */
  revision: Count,
});
export type PolicyRevisionResult = Infer<typeof PolicyRevisionResult>;

/**
 * Check these now: another system the firm runs changed labels or
 * permissions, and asked m365-mcp to look at the items again. Named items in
 * one partition, or the whole partition when `items` is null; never more than
 * one partition, and never the firm.
 *
 * It only marks. Each item named that the index holds under the source named,
 * or every item the partition holds, becomes due for checking: the next `due`
 * that hands the partition out lists it, ahead of the items due by age, and it
 * stays due until m365-mcp confirms it with a check made after the ask, or
 * removes it. A partition with an item asked about is handed out before one without,
 * once its hold has ended. Nothing is removed, hidden or turned on or off by
 * this call: an item goes only when m365-mcp answers `removed` for it in
 * `check_results`, under the work's lease, as for any check.
 *
 * Asking again is harmless: an item already due stays due once. A target
 * that is off, stopped or being cleared holds nothing to check, and answers
 * `marked: 0`.
 */
export const CheckNowRequest = obj({
  contract: Version,
  partition: PartitionRef,
  /** By source and id, as the index names them. Null asks about every item the partition holds. */
  items: nullable(arr(ItemRef, { min: 1, max: LIMITS.checkNowItems })),
});
export type CheckNowRequest = Infer<typeof CheckNowRequest>;

export const CheckNowResult = obj({
  contract: Version,
  ok: lit(true),
  /** Items now due for checking because of this call: those of the named the index holds, or every item the partition holds. */
  marked: Count,
});
export type CheckNowResult = Infer<typeof CheckNowResult>;

// The call tables.

/**
 * Which copy of m365-mcp makes a call: the one that answers people, or the
 * sync copy. Each holds its own identity, and the index refuses a call from
 * the other before reading it.
 */
export type CallerCopy = 'answering' | 'sync';

export interface Operation<Req, Res> {
  readonly request: Shape<Req>;
  readonly result: Shape<Res>;
  /** Every refusal code this call may answer with. */
  readonly refusals: readonly CallRefusalCode[];
  readonly by: CallerCopy;
}

function op<Req, Res>(by: CallerCopy, request: Shape<Req>, result: Shape<Res>, extra: readonly CallRefusalCode[] = []): Operation<Req, Res> {
  return { request, result, refusals: [...ANY_CALL, ...extra], by };
}

const WORK_REFUSALS: readonly CallRefusalCode[] = ['epoch_changed', 'target_stopped', 'lease_lost'];

/** Every call in the contract. m365-mcp makes each one and the index answers it; the index calls nothing. */
export const INDEX_OPERATIONS = {
  find: op('answering', FindRequest, FindResult, ['question_too_long', 'too_many_partitions', 'foreign_mailbox', 'person_limit', 'firm_busy', 'deadline', 'sites_loading']),
  forget: op('answering', ForgetRequest, ForgetResult),
  opt_in: op('answering', OptInRequest, OptInResult, ['stopped_since_seen', 'firm_clearing']),
  stop: op('answering', StopRequest, ClearStatus),
  clear: op('answering', ClearRequest, ClearStatus),
  clear_status: op('answering', ClearStatusRequest, ClearStatus, ['not_found']),
  status: op('answering', StatusRequest, StatusResult),
  subject_runs: op('answering', SubjectRunsRequest, SubjectRunsResult),
  approve_subject_run: op('answering', ApproveSubjectRunRequest, ApproveSubjectRunResult, ['not_found']),
  due: op('sync', DueRequest, DueResult),
  sources: op('sync', SourcesRequest, SourcesResult, [...WORK_REFUSALS, 'source_list_late', 'source_list_over_limit']),
  write: op('sync', WriteRequest, WriteResult, [...WORK_REFUSALS, 'tag_list_stale']),
  check_results: op('sync', CheckResultsRequest, CheckResultsResult, WORK_REFUSALS),
  presence: op('sync', PresenceRequest, PresenceResult, WORK_REFUSALS),
  pinned_list_lost: op('sync', PinnedListLostRequest, PinnedListLostResult, WORK_REFUSALS),
  policy_revision: op('sync', PolicyRevisionRequest, PolicyRevisionResult),
  check_now: op('sync', CheckNowRequest, CheckNowResult),
} as const;

/** The calls one copy of m365-mcp makes. */
export function callsBy(copy: CallerCopy): IndexOp[] {
  // eslint-disable-next-line security/detect-object-injection -- name is one of the table's own keys
  return (Object.keys(INDEX_OPERATIONS) as IndexOp[]).filter((name) => INDEX_OPERATIONS[name].by === copy);
}

export type IndexOp = keyof typeof INDEX_OPERATIONS;

type RequestOf<T> = T extends Operation<infer Q, unknown> ? Q : never;
type ResultOf<T> = T extends Operation<unknown, infer R> ? R : never;

export type IndexRequest<O extends IndexOp> = RequestOf<(typeof INDEX_OPERATIONS)[O]>;
export type IndexResult<O extends IndexOp> = ResultOf<(typeof INDEX_OPERATIONS)[O]>;

export type Answer<R> = R | Refusal;

/** Problems with an answer to `operation`, or an empty list. */
export function answerProblems<Req, Res>(operation: Operation<Req, Res>, value: unknown): string[] {
  if (typeof value === 'object' && value !== null && 'ok' in value && value.ok === false) {
    return problemsOf(refusalShape(operation.refusals), value);
  }
  return problemsOf(operation.result, value);
}

export function isRefusal(value: unknown): value is Refusal {
  return typeof value === 'object' && value !== null && 'ok' in value && value.ok === false;
}
