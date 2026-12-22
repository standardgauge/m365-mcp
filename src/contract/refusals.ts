// Refusal codes. Every refusal has a kind:
//
//   refused    Sending the same request again gets the same answer. Change the
//              request, or stop.
//   try_again  Nothing is wrong with the request. Send it again later, after
//              `retryAfterSeconds` when the answer gives one.
//
// Two tables. CALL_REFUSALS are the answers a whole call can get instead of a
// result. LIVE_READ_REFUSALS are the reasons m365-mcp's live read of one hit
// can fail during a question, with what the index does about each one and what
// the person asking is told.

export type RefusalKind = 'refused' | 'try_again';

export const CALL_REFUSAL_CODES = [
  // Any call
  'version_unsupported',
  'invalid_request',
  'unavailable',
  'throttled',
  // find
  'question_too_long',
  'too_many_partitions',
  'foreign_mailbox',
  'person_limit',
  'firm_busy',
  'deadline',
  'sites_loading',
  // opt_in, stop, clear
  'stopped_since_seen',
  'firm_clearing',
  // clear_status
  'not_found',
  // sources, write, check_results, presence, pinned_list_lost
  'epoch_changed',
  'target_stopped',
  'lease_lost',
  // write
  'tag_list_stale',
  // sources
  'source_list_late',
  'source_list_over_limit',
] as const;

export type CallRefusalCode = (typeof CALL_REFUSAL_CODES)[number];

export interface CallRefusalRule {
  readonly kind: RefusalKind;
  readonly meaning: string;
}

export const CALL_REFUSALS: ReadonlyMap<CallRefusalCode, CallRefusalRule> = new Map<CallRefusalCode, CallRefusalRule>([
  ['version_unsupported', { kind: 'refused', meaning: 'The request carries a contract major version this side does not speak.' }],
  ['invalid_request', { kind: 'refused', meaning: 'The request does not fit the schema, or breaks a rule stated beside it.' }],
  ['unavailable', { kind: 'try_again', meaning: 'This side is not ready to answer, for example while it catches up with the control record.' }],
  ['throttled', { kind: 'try_again', meaning: 'Too many calls. Back off for retryAfterSeconds.' }],
  ['question_too_long', { kind: 'refused', meaning: 'The question is longer than LIMITS.questionChars.' }],
  ['too_many_partitions', { kind: 'refused', meaning: 'More sites than LIMITS.sitesPerFind. The person is asked to name sites; nothing is dropped silently.' }],
  ['foreign_mailbox', { kind: 'refused', meaning: 'The partition list names a mailbox that is not the asking person\'s own.' }],
  ['person_limit', { kind: 'try_again', meaning: 'The person has asked LIMITS.findsPerPersonWindow questions in the window, or LIMITS.findsPerPersonDay in the day. Answer by keyword and say so.' }],
  ['firm_busy', { kind: 'try_again', meaning: 'Too many questions running at once, firm-wide. Answer by keyword and say so.' }],
  ['deadline', { kind: 'try_again', meaning: 'The question ran past LIMITS.findSeconds and was cancelled. Answer by keyword and say so.' }],
  ['sites_loading', { kind: 'try_again', meaning: 'The question searches a site while a site index is still being read into the database\'s memory, after a restart, a failover or a new build; read from disk it would run past LIMITS.findSeconds. Said whichever sites the question names. Answer by keyword and say so.' }],
  ['stopped_since_seen', { kind: 'refused', meaning: 'A stop covering the target was added after the record number the person saw. Refused for good; ask the person again.' }],
  ['firm_clearing', { kind: 'try_again', meaning: 'A whole-firm clear is under way. Nothing can be turned on until it finishes.' }],
  ['not_found', { kind: 'refused', meaning: 'No clear has this id, or no subject run waits for this tag number.' }],
  ['epoch_changed', { kind: 'refused', meaning: 'The partition was cleared or is being cleared since due handed out the work, or the epoch is not the one it handed out. Drop the work and ask what is due.' }],
  ['lease_lost', { kind: 'refused', meaning: 'The hold due gave this work has ended, or due has handed the partition out again since. Nothing in the request was stored. Drop the work and ask what is due; the cursors stored so far are handed back.' }],
  ['target_stopped', { kind: 'refused', meaning: 'The target is off: stopped, or the opt-in number is older than a stop that covers it. m365-mcp ends the matching grant and tells the person why.' }],
  ['tag_list_stale', { kind: 'refused', meaning: 'The write\'s tag list version is not the newest the index holds, by number and digest both, or in a pinned walk not the pinned one; or its list update replaces a version that is not the newest. Nothing in the write was stored. The refusal carries the newest version, or null when the index holds none. Read the list again and send it as replacing that one, before anything else.' }],
  ['source_list_late', { kind: 'refused', meaning: 'The part arrived too late to commit within LIMITS.sourceListSeconds of due handing out the work, or its transaction reached that point before committing. Before the last part the parts kept and the receipt are dropped; after it nothing changes. Send no write, drop the work, keep the grant and ask again.' }],
  ['source_list_over_limit', { kind: 'refused', meaning: 'The part is the over-limit marker: the partition has more than LIMITS.sourcesPerList sources after policy. Recorded as the partition\'s last error; the stored list and first-pass state stay as they were, and no write is taken under the lease. Send no write, drop the work, keep the grant and ask again.' }],
]);

export function kindOfCallRefusal(code: CallRefusalCode): RefusalKind {
  const rule = CALL_REFUSALS.get(code);
  if (rule === undefined) throw new Error('unknown refusal code');
  return rule.kind;
}

// The live read of one hit, during a question. One code for each row of the
// refusal table, and three for its last row, which is the "try again" kind.

export const LIVE_READ_REFUSAL_CODES = [
  'not_in_own_mailbox',
  'file_unavailable_to_caller',
  'policy_blocked',
  'key_or_personal_rule',
  'read_throttled',
  'read_timed_out',
  'label_unreadable',
] as const;

export type LiveReadRefusalCode = (typeof LIVE_READ_REFUSAL_CODES)[number];

export interface LiveReadRule {
  readonly kind: RefusalKind;
  /** Whether the hit is returned. Always false: a refused read returns nothing. */
  readonly returnHit: false;
  /** `forget`: m365-mcp calls forget for the item now. `keep`: the index keeps it. */
  readonly index: 'forget' | 'keep';
  /**
   * What the person asking learns. `unchecked_count`: they are told how many
   * hits weren't checked. `nothing`: the hit is simply absent. A policy refusal
   * is never reported, because that would confirm the item exists.
   */
  readonly tellCaller: 'unchecked_count' | 'nothing';
  readonly meaning: string;
}

export const LIVE_READ_REFUSALS: ReadonlyMap<LiveReadRefusalCode, LiveReadRule> = new Map<LiveReadRefusalCode, LiveReadRule>([
  ['not_in_own_mailbox', { kind: 'refused', returnHit: false, index: 'forget', tellCaller: 'nothing', meaning: 'Message not found in the caller\'s own mailbox.' }],
  ['file_unavailable_to_caller', { kind: 'refused', returnHit: false, index: 'keep', tellCaller: 'nothing', meaning: 'File not found, or access denied, for this caller. Says something about the caller and nothing about the file.' }],
  ['policy_blocked', { kind: 'refused', returnHit: false, index: 'forget', tellCaller: 'nothing', meaning: 'Folder denied or label blocked by administrator policy.' }],
  ['key_or_personal_rule', { kind: 'refused', returnHit: false, index: 'keep', tellCaller: 'nothing', meaning: 'Blocked only by this key, or on a shared site by this person\'s own rules.' }],
  ['read_throttled', { kind: 'try_again', returnHit: false, index: 'keep', tellCaller: 'unchecked_count', meaning: 'The read was throttled.' }],
  ['read_timed_out', { kind: 'try_again', returnHit: false, index: 'keep', tellCaller: 'unchecked_count', meaning: 'The read timed out.' }],
  ['label_unreadable', { kind: 'try_again', returnHit: false, index: 'keep', tellCaller: 'unchecked_count', meaning: 'The item\'s label could not be read.' }],
]);

/** The live-read codes after which m365-mcp tells the index to forget the item. */
export const FORGET_REASONS = ['not_in_own_mailbox', 'policy_blocked'] as const;
export type ForgetReason = (typeof FORGET_REASONS)[number];

export function liveReadRule(code: LiveReadRefusalCode): LiveReadRule {
  const rule = LIVE_READ_REFUSALS.get(code);
  if (rule === undefined) throw new Error('unknown live read code');
  return rule;
}
