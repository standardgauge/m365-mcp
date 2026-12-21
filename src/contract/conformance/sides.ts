// What a side hands the conformance suite. The index is called: it hands over
// a way to call it. m365-mcp makes every call and answers none: it hands over a
// way to run one step of its sync loop against an index the suite provides.
// Each also hands over a harness that sets up the situations the tests need.
// The fakes in ../fakes implement the harnesses with their switches. A real
// side implements them over its own test doubles: a Graph double behind
// m365-mcp, a test database behind the index.

import type { IndexOp, OptInRequest, PartitionRef, Source, Target, Viewer, WithoutTextReason } from '../schema';

/** Sends one request and resolves with the answer exactly as the side gave it. */
export type Caller<Op extends string> = (op: Op, request: unknown) => Promise<unknown>;

// The index.

export interface IndexHarness {
  /**
   * Rows the index holds for the target, counted the way a clear counts. The
   * suite compares a clear's counts with it, never with a fixed number, since
   * what a row is depends on how the side stores an item.
   */
  count(target: Target): Promise<number>;
  /** Chunks the index holds for the target: one for each numbered chunk of each item it keeps. */
  vectors(target: Target): Promise<number>;
  /** The next `calls` find calls answer `firm_busy`. */
  throttle(calls: number): Promise<void>;
  /** Records a clearing or restore drill, now, as passed or failed. */
  recordDrill(kind: 'clearing' | 'restore', passed: boolean): Promise<void>;
  /**
   * Does what the index does at its nightly start: pins a walk of every
   * partition to the newest tag list version when a name changed since the
   * last finished pass, or an approved subject run waits.
   */
  startNightly(): Promise<void>;
  /** Moves the side's clock forward. */
  advanceClock(seconds: number): Promise<void>;
  /** The side's current time, as the contract writes times. */
  now(): Promise<string>;
  /**
   * The next `sources` part that reaches its transaction is still in it when
   * the side's clock moves on by `seconds`, and only then reaches its last
   * statement. The transaction itself doesn't run any longer, so this never
   * trips LIMITS.sourcePartSeconds.
   */
  moveClockDuringNextPart(seconds: number): Promise<void>;
  /** The next `sources` part that reaches its transaction runs past LIMITS.sourcePartSeconds. */
  stallNextPart(): Promise<void>;
}

export interface IndexSide {
  readonly call: Caller<IndexOp>;
  readonly harness: IndexHarness;
}

// m365-mcp.

export interface FixtureItem {
  readonly itemId: string;
  readonly itemDate: string;
  readonly labels: readonly string[];
  readonly names: { readonly title?: string; readonly subject?: string; readonly path?: string };
  readonly chunks: readonly string[];
  /** Files only: the values of the library columns an administrator named for tags. */
  readonly columns?: readonly string[];
}

export interface FixtureTag {
  readonly number: number;
  readonly name: string;
  readonly otherNames: readonly string[];
  readonly type: string;
  readonly description: string;
  /** Who can open the entry in the list. */
  readonly visibleTo: 'everyone' | readonly string[];
}

export interface Fixture {
  readonly mailboxes: readonly { readonly owner: string; readonly folders: readonly { readonly folderId: string; readonly items: readonly FixtureItem[] }[] }[];
  readonly sites: readonly { readonly site: string; readonly reader: string; readonly drives: readonly { readonly driveId: string; readonly items: readonly FixtureItem[] }[] }[];
  /** The firm's tag list, or null when it keeps none. */
  readonly tags: readonly FixtureTag[] | null;
}

/** One fixture item, named the way the contract names it: grant, source and id. */
export interface ItemAt {
  readonly grant: PartitionRef;
  readonly source: Source;
  readonly itemId: string;
}

export interface McpHarness {
  /** Records an index grant for the mailbox or site, carrying this opt-in record number. */
  grant(ref: PartitionRef, optInRecord: number): Promise<void>;
  /** Ends the grant: the person opted out, signed out everywhere or left. */
  endGrant(ref: PartitionRef): Promise<void>;
  /** True while the mailbox or site has a live index grant. */
  hasLiveGrant(ref: PartitionRef): Promise<boolean>;
  /** Changes an item's text. Its content version changes. */
  editItem(at: ItemAt, chunks: readonly string[]): Promise<void>;
  deleteItem(at: ItemAt): Promise<void>;
  /** Puts a label on the item. This is a change to the item. */
  labelItem(at: ItemAt, label: string): Promise<void>;
  /** Adds a label to the blocked list. This is a rule change, not a change to any item. */
  blockLabel(label: string): Promise<void>;
  /** Reads and checks of this item fail for a passing reason, such as a throttled read or an unreadable label. */
  failItemTransiently(at: ItemAt): Promise<void>;
  /** While on, the change feed wrongly reports nothing, and moves on as if it had. */
  silenceFeed(on: boolean): Promise<void>;
  /** Every cursor handle issued so far is dead, as when Graph expires a delta token. */
  expireCursors(): Promise<void>;
  /** Renames a tag list entry. Its number stays. */
  renameTag(number: number, name: string): Promise<void>;
  /** Adds an entry to the tag list, or replaces the one with its number. */
  putTag(tag: FixtureTag): Promise<void>;
  /** Deletes an entry from the tag list. */
  deleteTag(number: number): Promise<void>;
  /** From now on the item can be read about and gives no text, for this reason. This is a change to the item. */
  withoutText(at: ItemAt, reason: WithoutTextReason): Promise<void>;
  /** Adds `count` empty folders or drives to the mailbox or site, which m365-mcp walks from now on. */
  addSources(ref: PartitionRef, count: number): Promise<void>;
  /**
   * m365-mcp restarts: everything it holds in memory only is gone, which is
   * the list it kept for a pinned walk. Grants and cursors are stored, and stay.
   */
  restart(): Promise<void>;
  advanceClock(seconds: number): Promise<void>;
}

/**
 * What another system the firm runs asked m365-mcp to check now, through its
 * webhook (7.9, "Clearing when something else changes"), once m365-mcp has
 * taken the call: named items, or a whole mailbox or site. Never the firm.
 */
export type CheckAsk =
  | { readonly kind: 'items'; readonly items: readonly ItemAt[] }
  | { readonly kind: 'partition'; readonly partition: PartitionRef };

/** One opt-in screen the console showed. */
export interface OptInScreen {
  /**
   * The person agreed on this screen. Sends `opt_in`, carrying the record
   * number read when the screen was shown, and records the grant if the
   * index accepts it. Resolves when that is done. Once the index has refused
   * this screen's opt-in for good it sends nothing: the person has to be
   * shown the screen again.
   */
  agree(): Promise<void>;
}

export interface McpSide {
  /**
   * One step of the sync loop against `index`: send the policy revision if it
   * rose, ask what is due, and do that work, following each feed to its end.
   * Resolves when the step is over. It calls nothing but `index`.
   */
  readonly syncStep: (index: Caller<IndexOp>) => Promise<void>;
  /**
   * The console shows `viewer` the screen that asks them to agree to `kind`
   * for `target`, from the copy that answers people. Reads what the screen
   * needs from `index` and resolves with the screen. It calls nothing but
   * `index`.
   */
  readonly showOptIn: (index: Caller<IndexOp>, viewer: Viewer, target: PartitionRef, kind: OptInRequest['kind']) => Promise<OptInScreen>;
  /**
   * m365-mcp took a webhook call asking it to check `ask` now. Its sync copy
   * marks what was asked with `check_now`: for each mailbox or site with a
   * live grant, the items by source and id in calls of at most
   * LIMITS.checkNowItems, or one call with `items: null` for the whole
   * partition. Nothing for one without a live grant, and nothing but
   * `check_now`: the check itself happens when `due` hands the items out. A
   * call refused as try again is kept and sent again, the same request, in the
   * next sync step before it asks what is due; one refused for good is
   * dropped. Resolves when every call has been answered. It calls nothing but
   * `index`.
   */
  readonly checkNow: (index: Caller<IndexOp>, ask: CheckAsk) => Promise<void>;
  readonly harness: McpHarness;
}

/** Builds a fresh side for one test. An m365-mcp side starts with the fixture loaded and no grants. */
export type MakeIndexSide = () => Promise<IndexSide>;
export type MakeMcpSide = (fixture: Fixture) => Promise<McpSide>;
