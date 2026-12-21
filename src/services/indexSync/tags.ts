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
 * What a mailbox write carries for name matching. Each write sends the list's
 * entries its partition's holder can open. A mailbox's holder is a person,
 * and the grant reads only their mail: it can't open the list, so the sync
 * copy can't tell which entries that person may open. The loop sends none.
 * That never widens what a person's items are matched against; it means mail
 * isn't tagged by name until a way to learn the person's entries is decided.
 */

import { Client } from '@microsoft/microsoft-graph-client';
import { CachedTokenCredential, ContainerAppManagedIdentityCredential } from '../managedIdentity.js';
import { describeListUpdate, listDigest, readTagList, tagDigestKey, tagSettings, type TagEntry } from '../tagList.js';
import { syncGraphIdentityClientId } from './config.js';
import type { ListUpdateOnWrite, TagListOnWrite, TagVersion } from './writer.js';

/** A whole read of the list gets this long. */
export const SYNC_TAG_READ_TIMEOUT_MS = 30_000;

export type SyncTagRead =
  /** The firm keeps no list: writes carry no tags. */
  | { kind: 'off' }
  /** The list couldn't be read in full, or the copy can't read it at all. Nothing is written this work. */
  | { kind: 'unavailable'; reason: string }
  | { kind: 'list'; digest: string; update(replaces: TagVersion | null): ListUpdateOnWrite };

/** What the loop remembers across works in this process. */
export interface TagState {
  /** The newest version the index accepted from this process or named in a stale refusal. */
  lastAccepted: TagVersion | null;
}

export function newTagState(): TagState {
  return { lastAccepted: null };
}

let credential: CachedTokenCredential | undefined;
let credentialFor: string | undefined;

/** Test hook. */
export function resetSyncTagCredentialForTests(): void {
  credential = undefined;
  credentialFor = undefined;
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
  if (!read.ok) return { kind: 'unavailable', reason: read.reason };
  return describeRead(read.entries, key);
}

/** The read, ready to send. Split out so tests can hand in entries. */
export function describeRead(entries: readonly TagEntry[], key: Buffer): SyncTagRead {
  const digest = listDigest(entries, key);
  return { kind: 'list', digest, update: (replaces) => describeListUpdate(entries, key, replaces) };
}

/** The entries a mailbox write carries for name matching: none (see above). */
export function mailboxEntries(): TagListOnWrite['entries'] {
  return [];
}
