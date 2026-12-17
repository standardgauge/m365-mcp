/**
 * The snapshot store's Blob client (REST over fetch with the app's storage
 * credential) and the configuration that picks a store.
 */
import { jest } from '@jest/globals';
import type { TokenCredential } from '@azure/core-auth';
import {
  BlobSnapshotStore,
  configuredSnapshotStore,
  DirectorySnapshotStore,
  listSnapshotRefs,
  nextSnapshotSequence,
  parseSnapshotName,
  snapshotName,
} from '../services/settingsSnapshotStore.js';

const credential: TokenCredential = { getToken: async () => ({ token: 'tok', expiresOnTimestamp: Date.now() + 3_600_000 }) };
const ENDPOINT = 'https://stbackup.blob.core.windows.net/';

type FetchArgs = [input: string | URL, init?: RequestInit];
let fetchMock: jest.Mock<(...args: FetchArgs) => Promise<Response>>;

beforeEach(() => {
  fetchMock = jest.fn<(...args: FetchArgs) => Promise<Response>>();
  global.fetch = fetchMock as unknown as typeof fetch;
});

describe('snapshot names', () => {
  it('round-trip the time and reason and sort by time, then by start order', () => {
    const a = snapshotName('2026-03-02T09:00:00.000Z', 'change', nextSnapshotSequence());
    const b = snapshotName('2026-03-02T09:00:00.000Z', 'periodic', nextSnapshotSequence());
    expect(parseSnapshotName(a)).toEqual({ name: a, takenAt: '2026-03-02T09:00:00.000Z', reason: 'change' });
    expect(b > a).toBe(true);
  });

  it('refuses names this build did not write, including traversal', () => {
    for (const bad of ['snapshots/../secret.json', '../x', 'snapshots/2026-03-02T09-00-00.000Z_change_abcd1234.json']) {
      expect(parseSnapshotName(bad)).toBeNull();
    }
  });
});

describe('BlobSnapshotStore', () => {
  const store = () => new BlobSnapshotStore(ENDPOINT, 'settings-snapshots', credential);

  it('uploads with a bearer token and never overwrites', async () => {
    fetchMock.mockResolvedValue(new Response(null, { status: 201 }));
    const name = snapshotName('2026-03-02T09:00:00.000Z', 'change', 1);
    await store().put(name, '{}');
    const [url, init] = fetchMock.mock.calls[0];
    expect(String(url)).toBe(`https://stbackup.blob.core.windows.net/settings-snapshots/${name}`);
    expect(init?.method).toBe('PUT');
    expect(init?.headers).toMatchObject({ Authorization: 'Bearer tok', 'x-ms-blob-type': 'BlockBlob', 'If-None-Match': '*' });
  });

  it('treats anything but 201 as a failed upload', async () => {
    fetchMock.mockResolvedValue(new Response(null, { status: 409 }));
    await expect(store().put(snapshotName('2026-03-02T09:00:00.000Z', 'change', 1), '{}')).rejects.toThrow(/HTTP 409/);
  });

  it('lists every page and returns newest first', async () => {
    const older = snapshotName('2026-03-01T09:00:00.000Z', 'periodic', 1);
    const newer = snapshotName('2026-03-02T09:00:00.000Z', 'change', 2);
    fetchMock
      .mockResolvedValueOnce(new Response(`<EnumerationResults><Blobs><Blob><Name>${older}</Name></Blob></Blobs><NextMarker>page2</NextMarker></EnumerationResults>`))
      .mockResolvedValueOnce(new Response(`<EnumerationResults><Blobs><Blob><Name>${newer}</Name></Blob><Blob><Name>snapshots/stray.txt</Name></Blob></Blobs><NextMarker/></EnumerationResults>`));
    const refs = await listSnapshotRefs(store());
    expect(refs.map((r) => r.name)).toEqual([newer, older]);
    const second = new URL(String(fetchMock.mock.calls[1][0]));
    expect(second.searchParams.get('marker')).toBe('page2');
    expect(second.searchParams.get('prefix')).toBe('snapshots/');
  });

  it('reads the version first written, not one written over it later', async () => {
    const name = snapshotName('2026-03-02T09:00:00.000Z', 'change', 1);
    const version = (id: string, current = false) =>
      `<Blob><Name>${name}</Name><VersionId>${id}</VersionId>${current ? '<IsCurrentVersion>true</IsCurrentVersion>' : ''}<Properties/></Blob>`;
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    fetchMock
      .mockResolvedValueOnce(new Response(`<EnumerationResults><Blobs>${version('2026-03-05T00:00:00.0000000Z', true)}</Blobs><NextMarker>p2</NextMarker></EnumerationResults>`))
      .mockResolvedValueOnce(new Response(`<EnumerationResults><Blobs>${version('2026-03-02T09:00:01.0000000Z')}</Blobs><NextMarker/></EnumerationResults>`))
      .mockResolvedValueOnce(new Response('original'));
    await expect(store().get(name)).resolves.toBe('original');
    const listing = new URL(String(fetchMock.mock.calls[0][0]));
    expect(listing.searchParams.get('include')).toBe('versions');
    expect(listing.searchParams.get('prefix')).toBe(name);
    const read = new URL(String(fetchMock.mock.calls[2][0]));
    expect(read.pathname).toBe(`/settings-snapshots/${name}`);
    expect(read.searchParams.get('versionid')).toBe('2026-03-02T09:00:01.0000000Z');
    expect(warn).toHaveBeenCalledWith(expect.stringContaining('written 2 times'));
    warn.mockRestore();
  });

  it('reads a snapshot from an account without versioning', async () => {
    const name = snapshotName('2026-03-02T09:00:00.000Z', 'change', 1);
    fetchMock
      .mockResolvedValueOnce(new Response(`<EnumerationResults><Blobs><Blob><Name>${name}</Name></Blob></Blobs><NextMarker/></EnumerationResults>`))
      .mockResolvedValueOnce(new Response('only'));
    await expect(store().get(name)).resolves.toBe('only');
    expect(new URL(String(fetchMock.mock.calls[1][0])).searchParams.has('versionid')).toBe(false);
  });

  it('will not fetch a name it did not write', async () => {
    await expect(store().get('snapshots/../../other/blob')).rejects.toThrow(/Not a snapshot name/);
    expect(fetchMock).not.toHaveBeenCalled();
  });
});

describe('configuredSnapshotStore', () => {
  const saved = { ...process.env };
  afterEach(() => {
    process.env = { ...saved };
  });

  it('is off when nothing is set, Blob when the endpoint is set, a directory otherwise', () => {
    delete process.env.SETTINGS_BACKUP_BLOB_ENDPOINT;
    delete process.env.SETTINGS_BACKUP_DIR;
    expect(configuredSnapshotStore()).toBeNull();
    process.env.SETTINGS_BACKUP_DIR = '/tmp/x';
    expect(configuredSnapshotStore()).toBeInstanceOf(DirectorySnapshotStore);
    process.env.SETTINGS_BACKUP_BLOB_ENDPOINT = ENDPOINT;
    const blob = configuredSnapshotStore();
    expect(blob).toBeInstanceOf(BlobSnapshotStore);
    expect(blob?.location).toBe('https://stbackup.blob.core.windows.net/settings-snapshots');
  });
});
