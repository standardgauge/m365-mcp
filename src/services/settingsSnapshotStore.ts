import { randomBytes } from 'crypto';
import { mkdir, readFile, readdir, writeFile } from 'fs/promises';
import { join } from 'path';
import type { TokenCredential } from '@azure/core-auth';
import { getStorageCredential } from './storageClient.js';
import type { SnapshotReason } from './settingsSnapshot.js';

/**
 * Where settings snapshots are kept. Production is a Blob container in a
 * storage account of its own (infra/settings-backup.bicep): Entra sign-in
 * only, versioned, with a locked time-based retention policy and a delete
 * lock, so neither the app nor anyone holding its identity can remove what was
 * first written under a name before retention ends. Writing over a name adds a
 * version and leaves the first one, which is the one read back. A directory
 * serves local development and the restore command when it is handed a
 * downloaded copy.
 *
 *   SETTINGS_BACKUP_BLOB_ENDPOINT  https://<account>.blob.core.windows.net
 *   SETTINGS_BACKUP_CONTAINER      container name, default settings-snapshots
 *   SETTINGS_BACKUP_DIR            a local directory, used when no endpoint is set
 *
 * The Blob client is a few REST calls over fetch with the app's storage
 * credential rather than @azure/storage-blob: the image carries no other use
 * for that package, and the three operations needed here are small.
 */

export interface SnapshotStore {
  /** Human-readable location, for logs and the console. Never carries a secret. */
  readonly location: string;
  /** Write a new snapshot. Never overwrites: names are unique and the write is conditional. */
  put(name: string, body: string): Promise<void>;
  /** Every snapshot name, in no particular order. */
  list(): Promise<string[]>;
  get(name: string): Promise<string>;
}

export const DEFAULT_SNAPSHOT_CONTAINER = 'settings-snapshots';
const SNAPSHOT_PREFIX = 'snapshots/';
// A name is snapshots/<takenAt with ':' as '-'>_<sequence>_<reason>_<random>.json,
// so names sort by time and carry everything the listing needs. The sequence
// orders snapshots one process started in the same millisecond.
const NAME_PATTERN = /^snapshots\/(\d{4}-\d{2}-\d{2}T\d{2}-\d{2}-\d{2}\.\d{3}Z)_(\d{6})_([a-z-]+)_([0-9a-f]{8})\.json$/;

export interface SnapshotRef {
  name: string;
  takenAt: string;
  reason: string;
}

let sequence = 0;

/** Take before capture starts, so a capture started later sorts later. */
export function nextSnapshotSequence(): number {
  sequence = (sequence + 1) % 1_000_000;
  return sequence;
}

export function snapshotName(takenAt: string, reason: SnapshotReason, seq: number): string {
  const stamp = new Date(takenAt).toISOString().replace(/:/g, '-');
  return `${SNAPSHOT_PREFIX}${stamp}_${String(seq).padStart(6, '0')}_${reason}_${randomBytes(4).toString('hex')}.json`;
}

/** The time and reason a snapshot name records, or null for a name this build did not write. */
export function parseSnapshotName(name: string): SnapshotRef | null {
  const m = NAME_PATTERN.exec(name);
  if (!m) return null;
  const takenAt = m[1].replace(/T(\d{2})-(\d{2})-(\d{2})/, 'T$1:$2:$3');
  if (Number.isNaN(Date.parse(takenAt))) return null;
  return { name, takenAt, reason: m[3] };
}

/** Every recognisable snapshot in the store, newest first. */
export async function listSnapshotRefs(store: SnapshotStore): Promise<SnapshotRef[]> {
  const refs = (await store.list())
    .map(parseSnapshotName)
    .filter((r): r is SnapshotRef => r !== null);
  return refs.sort((a, b) => (a.name < b.name ? 1 : a.name > b.name ? -1 : 0));
}

// ── Blob Storage ─────────────────────────────────────────────────────────────

const BLOB_API_VERSION = '2023-11-03';
const STORAGE_SCOPE = 'https://storage.azure.com/.default';

function xmlUnescape(s: string): string {
  return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}

function blobName(blobXml: string): string {
  return xmlUnescape(/<Name>([^<]*)<\/Name>/.exec(blobXml)?.[1] ?? '');
}

export class BlobSnapshotStore implements SnapshotStore {
  readonly location: string;
  private readonly base: string;

  constructor(endpoint: string, container: string, private readonly credential: TokenCredential = getStorageCredential()) {
    this.base = `${endpoint.replace(/\/+$/, '')}/${encodeURIComponent(container)}`;
    this.location = this.base;
  }

  private async headers(extra: Record<string, string> = {}): Promise<Record<string, string>> {
    const token = await this.credential.getToken(STORAGE_SCOPE);
    if (!token) throw new Error('No storage token');
    return { Authorization: `Bearer ${token.token}`, 'x-ms-version': BLOB_API_VERSION, ...extra };
  }

  async put(name: string, body: string): Promise<void> {
    const res = await fetch(`${this.base}/${name}`, {
      method: 'PUT',
      headers: await this.headers({
        'x-ms-blob-type': 'BlockBlob',
        'Content-Type': 'application/json',
        // Never replace an existing snapshot, even one with the same name.
        'If-None-Match': '*',
      }),
      body,
    });
    if (res.status !== 201) throw new Error(`Snapshot upload failed: HTTP ${res.status}`);
  }

  async list(): Promise<string[]> {
    return (await this.listBlobs(SNAPSHOT_PREFIX)).map(blobName).filter((n) => n !== '');
  }

  /** The <Blob> elements of a container listing, every page. */
  private async listBlobs(prefix: string, include?: 'versions'): Promise<string[]> {
    const blobs: string[] = [];
    let marker = '';
    do {
      const url = new URL(this.base);
      url.searchParams.set('restype', 'container');
      url.searchParams.set('comp', 'list');
      url.searchParams.set('prefix', prefix);
      if (include) url.searchParams.set('include', include);
      if (marker) url.searchParams.set('marker', marker);
      const res = await fetch(url, { headers: await this.headers() });
      if (!res.ok) throw new Error(`Snapshot listing failed: HTTP ${res.status}`);
      const xml = await res.text();
      for (const m of xml.matchAll(/<Blob>(.*?)<\/Blob>/gs)) blobs.push(m[1]);
      marker = xmlUnescape(/<NextMarker>([^<]*)<\/NextMarker>/.exec(xml)?.[1] ?? '');
    } while (marker);
    return blobs;
  }

  /**
   * The snapshot as it was first written. Retention stops anyone deleting a
   * version, but on a versioned account an unconditional PUT still succeeds:
   * it leaves the original in place as an older version and becomes the
   * current one, which a plain GET would return. So read the oldest version.
   */
  async get(name: string): Promise<string> {
    if (!parseSnapshotName(name)) throw new Error('Not a snapshot name');
    const versions = await this.versionsOf(name);
    if (versions.length > 1) {
      console.warn(`[settingsBackup] ${name} was written ${versions.length} times; reading the original. Something other than this server wrote to the snapshot container.`);
    }
    const url = new URL(`${this.base}/${name}`);
    if (versions.length > 0) url.searchParams.set('versionid', versions[0]);
    const res = await fetch(url, { headers: await this.headers() });
    if (!res.ok) throw new Error(`Snapshot download failed: HTTP ${res.status}`);
    return res.text();
  }

  /** Version ids of one blob, oldest first. They are timestamps, so they sort by time. Empty when the account is not versioned. */
  private async versionsOf(name: string): Promise<string[]> {
    const ids: string[] = [];
    for (const blob of await this.listBlobs(name, 'versions')) {
      const id = /<VersionId>([^<]*)<\/VersionId>/.exec(blob)?.[1];
      if (id && blobName(blob) === name) ids.push(xmlUnescape(id));
    }
    return ids.sort();
  }
}

// ── Local directory ──────────────────────────────────────────────────────────

export class DirectorySnapshotStore implements SnapshotStore {
  readonly location: string;

  constructor(private readonly dir: string) {
    this.location = dir;
  }

  private path(name: string): string {
    if (!parseSnapshotName(name)) throw new Error('Not a snapshot name');
    return join(this.dir, name);
  }

  async put(name: string, body: string): Promise<void> {
    const path = this.path(name);
    // eslint-disable-next-line security/detect-non-literal-fs-filename -- the configured snapshot directory
    await mkdir(join(this.dir, SNAPSHOT_PREFIX), { recursive: true });
    // eslint-disable-next-line security/detect-non-literal-fs-filename -- path is checked against NAME_PATTERN
    await writeFile(path, body, { flag: 'wx', mode: 0o600 });
  }

  async list(): Promise<string[]> {
    try {
      // eslint-disable-next-line security/detect-non-literal-fs-filename -- the configured snapshot directory
      return (await readdir(join(this.dir, SNAPSHOT_PREFIX))).map((n) => `${SNAPSHOT_PREFIX}${n}`);
    } catch (err) {
      if ((err as { code?: string }).code === 'ENOENT') return [];
      throw err;
    }
  }

  async get(name: string): Promise<string> {
    // eslint-disable-next-line security/detect-non-literal-fs-filename -- path is checked against NAME_PATTERN
    return readFile(this.path(name), 'utf8');
  }
}

// ── Memory (tests) ───────────────────────────────────────────────────────────

export class MemorySnapshotStore implements SnapshotStore {
  readonly location = 'memory';
  readonly blobs = new Map<string, string>();
  async put(name: string, body: string): Promise<void> {
    if (this.blobs.has(name)) throw new Error('Snapshot exists');
    this.blobs.set(name, body);
  }
  async list(): Promise<string[]> { return [...this.blobs.keys()]; }
  async get(name: string): Promise<string> {
    const body = this.blobs.get(name);
    if (body === undefined) throw new Error('Snapshot not found');
    return body;
  }
}

// ── Configuration ────────────────────────────────────────────────────────────

let override: SnapshotStore | null | undefined;

/**
 * The configured store, or null when backup is not configured. Read from the
 * environment on each call so the restore command and tests can point it
 * elsewhere.
 */
export function configuredSnapshotStore(): SnapshotStore | null {
  if (override !== undefined) return override;
  const endpoint = process.env.SETTINGS_BACKUP_BLOB_ENDPOINT?.trim();
  if (endpoint) {
    const container = process.env.SETTINGS_BACKUP_CONTAINER?.trim() || DEFAULT_SNAPSHOT_CONTAINER;
    return new BlobSnapshotStore(endpoint, container);
  }
  const dir = process.env.SETTINGS_BACKUP_DIR?.trim();
  if (dir) return new DirectorySnapshotStore(dir);
  return null;
}

/** Use `store` instead of the environment's; `undefined` goes back to the environment. */
export function setSnapshotStoreForTests(store: SnapshotStore | null | undefined): void {
  override = store;
}
