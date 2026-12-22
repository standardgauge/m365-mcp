/**
 * The sync loop calls the index only at a private address
 * (services/indexSync/privateAddress.ts, docs/index-sync.md).
 *
 *  - Which addresses count as private, IPv4 and IPv6, mapped forms included.
 *  - The settings refuse a public address literal, and anything but https.
 *  - The image refuses to start when the writer's name has any public answer,
 *    or doesn't resolve, and starts when every answer is private. With the
 *    loop off it checks nothing.
 *  - The connection-time lookup refuses a public answer, so a name that
 *    changes its answer after startup is refused at the next connection.
 */
import type { LookupAddress } from 'node:dns';
import { checkWriterAddress, isPrivateAddress, privateLiteralProblem, privateOnlyLookup, PublicAddressError } from '../services/indexSync/privateAddress.js';
import { syncLoopSettings, SyncLoopConfigError } from '../services/indexSync/config.js';
import { runStartupSyncLoopCheck } from '../startup/checkKeys.js';

const resolverOf = (answers: Record<string, string[]>) => async (host: string): Promise<LookupAddress[]> => {
  const list = answers[host];
  if (!list) throw Object.assign(new Error(`ENOTFOUND ${host}`), { code: 'ENOTFOUND' });
  return list.map((address) => ({ address, family: address.includes(':') ? 6 : 4 }));
};

function loopEnv(extra: Record<string, string> = {}): NodeJS.ProcessEnv {
  return {
    MCP_RUN_MODE: 'sync',
    MCP_INDEX_GRANTS_ENABLED: 'true',
    MCP_CHANGE_FEED_ENABLED: 'true',
    INDEX_SYNC_ENABLED: 'true',
    MCP_INDEX_SYNC_LOOP_ENABLED: 'true',
    MCP_INDEX_WRITER_URL: 'https://index-writer.internal.example.net',
    MCP_INDEX_WRITER_AUDIENCE: 'api://index-writer',
    MCP_INDEX_WRITER_IDENTITY_CLIENT_ID: '33333333-3333-3333-3333-333333333333',
    ...extra,
  };
}

describe('private addresses', () => {
  it.each([
    '10.0.0.1', '10.255.255.255', '172.16.0.1', '172.31.255.254', '192.168.1.1', '100.64.0.1', '100.127.255.255',
    'fd00::1', 'fc12:3456::1', '::ffff:10.1.2.3', '::ffff:a01:203',
  ])('%s is private', (ip) => {
    expect(isPrivateAddress(ip)).toBe(true);
  });

  it.each([
    '8.8.8.8', '172.15.255.255', '172.32.0.1', '192.169.0.1', '100.63.255.255', '100.128.0.1',
    '127.0.0.1', '169.254.169.254', '0.0.0.0', '255.255.255.255',
    '::1', '::', 'fe80::1', '2001:db8::1', '2606:4700::1111', '::ffff:8.8.8.8', '::ffff:7f00:1',
    'not-an-address', '', '10.0.0', '10.0.0.256',
  ])('%s is not private', (ip) => {
    expect(isPrivateAddress(ip)).toBe(false);
  });

  it('a public literal in a URL is a problem, a private one or a name is not', () => {
    expect(privateLiteralProblem('8.8.8.8')).toMatch(/not a private address/);
    expect(privateLiteralProblem('[2001:db8::1]')).toMatch(/not a private address/);
    expect(privateLiteralProblem('10.1.2.3')).toBeNull();
    expect(privateLiteralProblem('[fd00::5]')).toBeNull();
    expect(privateLiteralProblem('index-writer.internal.example.net')).toBeNull();
  });
});

describe('the settings', () => {
  it('take a private https URL and a client id', () => {
    const s = syncLoopSettings(loopEnv());
    expect(s.writer.url.hostname).toBe('index-writer.internal.example.net');
    expect(s.workers).toBe(1);
    expect(() => syncLoopSettings(loopEnv({ INDEX_SYNC_TAG_COLUMNS: 'Client,Deal' }))).not.toThrow();
  });

  it.each([
    ['http, not https', { MCP_INDEX_WRITER_URL: 'http://10.0.0.4' }],
    ['a public address literal', { MCP_INDEX_WRITER_URL: 'https://20.1.2.3' }],
    ['the metadata endpoint', { MCP_INDEX_WRITER_URL: 'https://169.254.169.254' }],
    ['user info', { MCP_INDEX_WRITER_URL: 'https://a:b@10.0.0.4' }],
    ['no audience', { MCP_INDEX_WRITER_AUDIENCE: '' }],
    ['no identity', { MCP_INDEX_WRITER_IDENTITY_CLIENT_ID: '' }],
    ['too many workers', { MCP_INDEX_SYNC_WORKERS: '9' }],
    ['the answering copy', { MCP_RUN_MODE: 'answer' }],
    ['the change feed off', { MCP_CHANGE_FEED_ENABLED: 'false' }],
    ['a tag column that is not a column name', { INDEX_SYNC_TAG_COLUMNS: 'Client,Deal)' }],
  ])('refuse %s', (_name, extra) => {
    expect(() => syncLoopSettings(loopEnv(extra))).toThrow(SyncLoopConfigError);
  });
});

describe('checking the writer\'s address', () => {
  it('passes when every answer is private', async () => {
    const url = new URL('https://index-writer.internal.example.net');
    await expect(checkWriterAddress(url, resolverOf({ 'index-writer.internal.example.net': ['10.0.4.5', 'fd00::5'] }))).resolves.toEqual(['10.0.4.5', 'fd00::5']);
  });

  it('refuses when any answer is public', async () => {
    const url = new URL('https://index-writer.internal.example.net');
    await expect(checkWriterAddress(url, resolverOf({ 'index-writer.internal.example.net': ['10.0.4.5', '20.50.60.70'] }))).rejects.toBeInstanceOf(PublicAddressError);
  });

  it('refuses a name with no answers', async () => {
    await expect(checkWriterAddress(new URL('https://x.example'), async () => [])).rejects.toBeInstanceOf(PublicAddressError);
  });
});

describe('the image\'s startup check', () => {
  const lines: string[] = [];
  const log = (l: string): void => void lines.push(l);
  beforeEach(() => void (lines.length = 0));

  it('refuses to start when the writer resolves to a public address', async () => {
    const code = await runStartupSyncLoopCheck(loopEnv(), log, resolverOf({ 'index-writer.internal.example.net': ['52.1.2.3'] }));
    expect(code).toBe(1);
    expect(lines.join('\n')).toMatch(/Refusing to start/);
  });

  it('refuses to start when the name doesn\'t resolve', async () => {
    expect(await runStartupSyncLoopCheck(loopEnv(), log, resolverOf({}))).toBe(1);
  });

  it('refuses to start on a public literal without resolving anything', async () => {
    let asked = false;
    const code = await runStartupSyncLoopCheck(loopEnv({ MCP_INDEX_WRITER_URL: 'https://40.1.2.3' }), log, async () => {
      asked = true;
      return [];
    });
    expect(code).toBe(1);
    expect(asked).toBe(false);
  });

  it('starts when every answer is private', async () => {
    expect(await runStartupSyncLoopCheck(loopEnv(), log, resolverOf({ 'index-writer.internal.example.net': ['10.9.8.7'] }))).toBe(0);
  });

  it('checks nothing with the loop off, or in the answering copy', async () => {
    const never = async (): Promise<LookupAddress[]> => {
      throw new Error('resolved');
    };
    expect(await runStartupSyncLoopCheck(loopEnv({ MCP_INDEX_SYNC_LOOP_ENABLED: '' }), log, never)).toBe(0);
    expect(await runStartupSyncLoopCheck(loopEnv({ MCP_RUN_MODE: '' }), log, never)).toBe(0);
    expect(await runStartupSyncLoopCheck({}, log, never)).toBe(0);
  });
});

describe('the lookup every connection makes', () => {
  function look(answers: string[], all: boolean): Promise<{ err: NodeJS.ErrnoException | null; address: unknown }> {
    return new Promise((resolve) => {
      privateOnlyLookup('w.example', all ? { all: true } : {}, (err, address) => resolve({ err, address }), resolverOf({ 'w.example': answers }));
    });
  }

  it('answers with the private addresses', async () => {
    expect((await look(['10.0.0.9'], false)).address).toBe('10.0.0.9');
    expect((await look(['10.0.0.9', 'fd00::9'], true)).address).toEqual([{ address: '10.0.0.9', family: 4 }, { address: 'fd00::9', family: 6 }]);
  });

  it('refuses the connection when an answer is public, as after the name changed', async () => {
    const { err } = await look(['10.0.0.9', '13.107.6.152'], true);
    expect(err).toBeInstanceOf(PublicAddressError);
    expect((await look(['13.107.6.152'], false)).err).toBeInstanceOf(PublicAddressError);
  });
});
