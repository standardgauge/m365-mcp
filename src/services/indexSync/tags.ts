/**
 * The tag list as the sync loop sends it (docs/index-sync.md, "Tags").
 *
 * The sync copy reads the whole list with its own Graph identity, after a
 * work has been handed out and never before, and describes it to the index by
 * keyed digests (tagList.ts). The index numbers each version it accepts, and
 * a write must carry the newest one by number and digest, so the loop keeps
 * the last version the index accepted from it, in memory only. After a
 * restart it knows none: its first update replaces none, the index answers
 * stale with its newest, and the next one replaces that.
 *
 * The loop also keeps the entries of each version the index accepted, in
 * memory only, so a walk pinned to a version tags with that version's list
 * even after the list has changed. A pinned walk whose version it no longer
 * holds, and can't read back because the list now reads as another version,
 * is reported to the index with pinned_list_lost.
 *
 * What a write carries for name matching. A mailbox write carries the whole
 * list as the sync copy read it. The grant reads only the person's mail and
 * can't open the list, so the sync copy can't tell which entries that person
 * may open; the decision for mail is to match it against every entry. The
 * index stores only entry numbers, and a question can filter only by entries
 * the asker can open. What that costs: the index's database records that a
 * person's mail mentions a name whose entry they can't open. A site write
 * carries no entries yet.
 */

import { Client } from '@microsoft/microsoft-graph-client';
import { CachedTokenCredential, ContainerAppManagedIdentityCredential } from '../managedIdentity.js';
import { describeListUpdate, listDigest, readTagList, tagDigestKey, tagSettings, type TagEntry } from '../tagList.js';
import { syncGraphIdentityClientId } from './config.js';
import type { ListUpdateOnWrite, PartitionRef, TagListOnWrite, TagVersion } from './writer.js';

/** A whole read of the list gets this long. */
export const SYNC_TAG_READ_TIMEOUT_MS = 30_000;

export type SyncTagRead =
  /** The firm keeps no list: writes carry no tags. */
  | { kind: 'off' }
  /** The list couldn't be read in full, or the copy can't read it at all. Nothing is written this work. */
  | { kind: 'unavailable'; reason: string }
  | { kind: 'list'; digest: string; entries: TagEntries; update(replaces: TagVersion | null): ListUpdateOnWrite };

export type TagEntries = TagListOnWrite['entries'];

/** Versions whose entries the loop keeps for pinned walks. A walk pinned to one older than these reports its list lost. */
export const KEPT_VERSIONS = 4;

/** What the loop remembers across works in this process. */
export interface TagState {
  /** The newest version the index accepted from this process or named in a stale refusal. */
  lastAccepted: TagVersion | null;
  /** The entries of each version the index accepted, or a pinned walk read back, by version number. Newest last. */
  kept: Map<number, { digest: string; entries: TagEntries }>;
}

export function newTagState(): TagState {
  return { lastAccepted: null, kept: new Map() };
}

/** Keeps a version's entries for pinned walks, dropping the oldest past KEPT_VERSIONS. */
export function keepVersion(state: TagState, version: TagVersion, entries: TagEntries): void {
  state.kept.delete(version.number);
  state.kept.set(version.number, { digest: version.digest, entries });
  for (const number of state.kept.keys()) {
    if (state.kept.size <= KEPT_VERSIONS) break;
    state.kept.delete(number);
  }
}

/**
 * The entries a pinned walk tags with: those kept for its version, or the
 * list read now when it still reads as that version, which is then kept.
 * Null when neither: the list is lost.
 */
export function pinnedEntries(state: TagState, pinned: TagVersion, read: SyncTagRead): TagEntries | null {
  const kept = state.kept.get(pinned.number);
  if (kept && kept.digest === pinned.digest) return kept.entries;
  if (read.kind === 'list' && read.digest === pinned.digest) {
    keepVersion(state, pinned, read.entries);
    return read.entries;
  }
  return null;
}

let credential: CachedTokenCredential | undefined;
let credentialFor: string | undefined;
/** The last reason the list was unreadable, so the administrator is told once per change. */
let lastUnavailable: string | null = null;

/** Test hook. */
export function resetSyncTagCredentialForTests(): void {
  credential = undefined;
  credentialFor = undefined;
  lastUnavailable = null;
}

function syncGraph(clientId: string): Pick<Client, 'api'> {
  if (credentialFor !== clientId) {
    credential = new CachedTokenCredential(new ContainerAppManagedIdentityCredential(clientId));
    credentialFor = clientId;
  }
  const cred = credential as CachedTokenCredential;
  return Client.initWithMiddleware({ authProvider: { getAccessToken: async () => (await cred.getToken('https://graph.microsoft.com/.default')).token } });
}

/** Read the list whole with the sync copy's Graph identity. */
export async function readSyncTagList(env: NodeJS.ProcessEnv = process.env): Promise<SyncTagRead> {
  const settings = tagSettings(env);
  if (!settings.enabled) return { kind: 'off' };
  const key = tagDigestKey(env);
  if (!key) return { kind: 'unavailable', reason: 'no_digest_key' };
  const clientId = syncGraphIdentityClientId(env);
  if (!clientId) return { kind: 'unavailable', reason: 'no_graph_identity' };
  const read = await readTagList(syncGraph(clientId), settings.location, 'whole', AbortSignal.timeout(SYNC_TAG_READ_TIMEOUT_MS));
  if (!read.ok) {
    const reason = 'limit' in read && read.limit ? `${read.reason}:${read.limit}` : read.reason;
    noteUnavailable(reason);
    return { kind: 'unavailable', reason };
  }
  lastUnavailable = null;
  return describeRead(read.entries, key);
}

/**
 * An unreadable list stops the sync copy's writes, so the administrator is told why, and which
 * size limit was passed when that is the reason. Once per change, not on every work. Names a
 * code and a limit only, never an entry.
 */
function noteUnavailable(reason: string): void {
  if (reason === lastUnavailable) return;
  lastUnavailable = reason;
  console.warn(`[indexSync] tag list unreadable, nothing is written until it reads whole: ${reason}`);
}

/** The read, ready to send. Split out so tests can hand in entries. */
export function describeRead(entries: readonly TagEntry[], key: Buffer): SyncTagRead {
  const digest = listDigest(entries, key);
  const onWrite = entries.map((e) => ({ number: e.number, name: e.name, otherNames: [...e.otherNames], type: e.type, description: e.description }));
  return { kind: 'list', digest, entries: onWrite, update: (replaces) => describeListUpdate(entries, key, replaces) };
}

/** The entries a write carries for name matching: the whole list for a mailbox, none yet for a site (see above). */
export function entriesFor(partition: PartitionRef, entries: TagEntries): TagEntries {
  return partition.kind === 'mailbox' ? entries : [];
}
