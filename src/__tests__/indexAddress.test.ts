/**
 * The templates check an index address the way the image does, and set the
 * index settings only when they are given.
 *
 * The sync copy refuses to start with the loop on and a writer URL that isn't
 * https, carries user info, a query or a fragment, or names a public address
 * (src/services/indexSync/config.ts). infra/index-address.bicep makes the same
 * check at deployment, as far as a template can: it can't resolve a name, so a
 * name passes there and is resolved by the image. infra/snapshots/index-address
 * evaluates that function over fixed cases, and CI's Template Snapshots job
 * fails if the evaluation changes. These tests hold the results to the cases,
 * run every case through the image's own check so the template never accepts
 * a URL the image refuses, and read the template snapshots to show what the
 * parameters set.
 */
import { readFileSync } from 'fs';
import { join } from 'path';
import { syncLoopSettings } from '../services/indexSync/config';

const root = join(__dirname, '..', '..');
const read = (path: string): string => readFileSync(join(root, path), 'utf8');

interface Result { label: string; url: string; want: boolean; got: boolean; problem: string }
const results: Result[] = JSON.parse(read('infra/snapshots/index-address.snapshot.json')).outputs.urlResults;

/** True when the image would take `url` as the writer URL, before resolving a name. */
function imageAccepts(url: string): boolean {
  try {
    syncLoopSettings({
      MCP_RUN_MODE: 'sync',
      MCP_INDEX_GRANTS_ENABLED: 'true',
      MCP_CHANGE_FEED_ENABLED: 'true',
      INDEX_SYNC_ENABLED: 'true',
      MCP_INDEX_WRITER_URL: url,
      MCP_INDEX_WRITER_AUDIENCE: 'api://index-writer',
      MCP_INDEX_WRITER_IDENTITY_CLIENT_ID: '00000000-0000-0000-0000-000000000001',
    });
    return true;
  } catch {
    return false;
  }
}

// Where the template is deliberately stricter than the image: it doesn't
// follow the URL parser's rewrite of a short IPv4 host (10.1.2 is 10.1.0.2,
// 167772161 is 10.0.0.1), and reads an IPv6 host only as written. The image
// would accept these; the template asks for the plain form instead. Nothing
// the image refuses may be listed here: the test above holds that.
const STRICTER = ['three parts', 'one number', 'IPv4-mapped, private'];

describe('infra/index-address.bicep, evaluated', () => {
  it('every case comes out as wanted', () => {
    expect(results.length).toBeGreaterThan(0);
    for (const r of results) expect({ label: r.label, got: r.got }).toEqual({ label: r.label, got: r.want });
  });

  it('a refusal says what is wrong, and an acceptance says nothing', () => {
    for (const r of results) expect({ label: r.label, problem: r.problem === '' }).toEqual({ label: r.label, problem: r.got });
  });

  it('never accepts a URL the image refuses', () => {
    for (const r of results.filter((x) => x.got)) expect({ label: r.label, image: imageAccepts(r.url) }).toEqual({ label: r.label, image: true });
  });

  it('refuses what the image refuses, except where it is stricter on purpose', () => {
    const disagree = results.filter((r) => r.got !== imageAccepts(r.url)).map((r) => r.label);
    expect(disagree.sort()).toEqual([...STRICTER].sort());
    for (const label of STRICTER) expect(results.find((r) => r.label === label)?.got).toBe(false);
  });

  it('covers each range at its edges and each kind of refusal', () => {
    const labels = results.map((r) => `${r.label}:${r.want}`);
    expect(labels).toEqual(expect.arrayContaining([
      'a name:true', '10/8:true', '172.16/12, low end:true', '172.16/12, high end:true', '192.168/16:true',
      '100.64/10, low end:true', '100.64/10, high end:true', 'unique local fc:true',
      'empty:false', 'http:false', 'user info:false', 'query:false', 'fragment:false',
      'public IPv4:false', 'just below 172.16/12:false', 'just above 172.16/12:false', 'just above 100.64/10:false',
      'loopback:false', 'link-local, the metadata endpoint:false', 'IPv6 loopback:false', 'IPv6 link-local:false', 'IPv6 public:false',
      // The whole authority, not just the host.
      'the highest port:true', 'text after the closing bracket:false', 'a port that is not a number:false', 'a port over 65535:false',
      'a second colon:false', 'unbracketed IPv6:false', 'IPv6 with a group that is not hex:false', 'IPv6 with two :::false',
      'unclosed bracket:false', 'a space in the name:false',
    ]));
  });
});

interface Env { name: string; value?: string }
interface Resource { type: string; name: string; properties: { template?: { containers?: { env?: Env[] }[] } } }
const appEnv = (snapshot: string, app: string): Map<string, string | undefined> => {
  const res: Resource[] = JSON.parse(read(`infra/snapshots/${snapshot}.snapshot.json`)).predictedResources;
  const found = res.find((r) => r.type === 'Microsoft.App/containerApps' && r.name === app);
  if (!found) throw new Error(`${snapshot} deploys no ${app}`);
  return new Map((found.properties.template?.containers ?? []).flatMap((c) => c.env ?? []).map((e) => [e.name, e.value]));
};

const ANSWERING = ['SEARCH_BY_MEANING_INDEX_URL', 'SEARCH_BY_MEANING_INDEX_AUDIENCE'];
const WRITER = ['MCP_INDEX_WRITER_URL', 'MCP_INDEX_WRITER_AUDIENCE', 'MCP_INDEX_WRITER_IDENTITY_CLIENT_ID'];

describe.each(['main', 'container-app'])('infra/%s.bicep, the index settings', (template) => {
  it('sets none of them when no parameter is given', () => {
    for (const option of ['default', 'zone-redundant', 'companion-subnets', 'sync-copy']) {
      const answering = appEnv(`${template}.${option}`, 'm365-mcp');
      for (const name of [...ANSWERING, ...WRITER]) expect({ option, name, set: answering.has(name) }).toEqual({ option, name, set: false });
    }
    const sync = appEnv(`${template}.sync-copy`, 'm365-mcp-sync');
    for (const name of [...ANSWERING, ...WRITER]) expect({ name, set: sync.has(name) }).toEqual({ name, set: false });
  });

  it('sets each on its own app when the parameters are given', () => {
    const answering = appEnv(`${template}.index.sync-copy`, 'm365-mcp');
    const sync = appEnv(`${template}.index.sync-copy`, 'm365-mcp-sync');
    expect(answering.get('SEARCH_BY_MEANING_INDEX_URL')).toBe('https://index-api.example.com');
    expect(answering.get('SEARCH_BY_MEANING_INDEX_AUDIENCE')).toMatch(/^api:\/\//);
    expect(sync.get('MCP_INDEX_WRITER_URL')).toBe('https://10.40.4.10:8443');
    expect(sync.get('MCP_INDEX_WRITER_AUDIENCE')).toMatch(/^api:\/\//);
    // The loop calls the writer as the sync copy's own identity.
    expect(sync.get('MCP_INDEX_WRITER_IDENTITY_CLIENT_ID')).toBe(sync.get('SYNC_IDENTITY_CLIENT_ID'));
    expect(sync.get('MCP_INDEX_WRITER_IDENTITY_CLIENT_ID')).toMatch(/userAssignedIdentities\/m365-mcp-sync'/);
    // Neither app gets the other's.
    for (const name of WRITER) expect(answering.has(name)).toBe(false);
    for (const name of ANSWERING) expect(sync.has(name)).toBe(false);
  });

  it('checks both URLs with indexUrlProblem', () => {
    const src = read(`infra/${template}.bicep`);
    expect(src).toMatch(/^import \{ indexUrlProblem \} from 'index-address\.bicep'$/m);
    expect(src).toContain("value: empty(indexUrlProblem(searchByMeaningIndexUrl)) ? trim(searchByMeaningIndexUrl) : fail(");
    expect(src).toMatch(/^\s*writerUrl: mcpIndexWriterUrl$/m);
  });
});

it('infra/sync-copy.bicep checks the writer URL with indexUrlProblem', () => {
  const src = read('infra/sync-copy.bicep');
  expect(src).toMatch(/^import \{ indexUrlProblem \} from 'index-address\.bicep'$/m);
  expect(src).toContain("value: empty(indexUrlProblem(writerUrl)) ? trim(writerUrl) : fail(");
});
