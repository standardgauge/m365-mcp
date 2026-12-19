/**
 * The limits a grant puts on what the sync copy reads from a person's mail,
 * whatever the index asked for: the folders it never reads (Junk, Deleted
 * Items and Drafts) and the oldest mail it reads. The change feed and the
 * batch read apply them when a grant hands them over (indexGrants/grantUse.ts).
 */
export interface MailBounds {
  /** Canonical ids of the folders that are never read, as Graph returned them for this mailbox. */
  excludedFolderIds: ReadonlySet<string>;
  /** Mail received before this instant (ISO 8601) is outside the window. */
  receivedOnOrAfter: string;
}

/** Graph's names for the folders a grant never reads. */
export const EXCLUDED_WELL_KNOWN_FOLDERS = ['junkemail', 'deleteditems', 'drafts'] as const;

/** True when any of `ids` (as given, or as Graph resolved it) is an excluded folder. */
export function isExcludedFolder(bounds: MailBounds, ...ids: ReadonlyArray<string | undefined>): boolean {
  return ids.some((id) => typeof id === 'string' && (bounds.excludedFolderIds.has(id) || (EXCLUDED_WELL_KNOWN_FOLDERS as readonly string[]).includes(id.toLowerCase())));
}

/** True when a message received at `received` is inside the window. A missing or unreadable time is outside. */
export function isInWindow(bounds: MailBounds, received: unknown): boolean {
  if (typeof received !== 'string') return false;
  const t = Date.parse(received);
  return !Number.isNaN(t) && t >= Date.parse(bounds.receivedOnOrAfter);
}
