/**
 * Sync copy defaults invariant.
 *
 * The answering app and the sync copy (docs/sync-copy.md) must carry the same
 * default deny entries: DEFAULT_MAIL_DENY_FOLDERS and the other settings
 * getDefaultDenyPaths reads (src/services/denyList.ts). The change feed reads
 * through grants in the sync copy and applies the sync copy's own defaults, so
 * a folder the answering app denies by default and the sync copy does not
 * would be readable through a grant. The defaults also feed the policy
 * revision's digest (src/services/changeFeed/policyRevision.ts); two copies
 * with different defaults would each raise the revision after the other.
 *
 * Each template passes both apps one value, `defaultDenyEnv`. This test holds
 * that in what the templates evaluate to (infra/snapshots/, kept current by
 * CI's Template Snapshots job) and in their source.
 */
import { readFileSync, readdirSync } from 'fs';
import { join } from 'path';
import { DEFAULT_DENY_ENV_VAR_NAMES } from '../services/denyList.js';

const root = join(__dirname, '..', '..');
const read = (p: string): string => readFileSync(join(root, p), 'utf8');

interface EnvEntry {
  name: string;
  value?: unknown;
  secretRef?: string;
}
interface Resource {
  type: string;
  name: string;
  properties?: { template?: { containers?: { env?: EnvEntry[] }[] } };
}
interface Snapshot {
  predictedResources: Resource[];
}

const snapshot = (name: string): Snapshot =>
  JSON.parse(read(`infra/snapshots/${name}.snapshot.json`)) as Snapshot;

const env = (app: Resource): EnvEntry[] =>
  (app.properties?.template?.containers ?? []).flatMap((c) => c.env ?? []);

const isSync = (app: Resource): boolean =>
  env(app).some((e) => e.name === 'MCP_RUN_MODE' && e.value === 'sync');

/** The default deny entries an app carries, sorted by name. */
const defaults = (app: Resource): EnvEntry[] =>
  env(app)
    .filter((e) => DEFAULT_DENY_ENV_VAR_NAMES.includes(e.name))
    .sort((a, b) => a.name.localeCompare(b.name));

const apps = (name: string): { answering: Resource; sync: Resource } => {
  const all = snapshot(name).predictedResources.filter((r) => r.type.toLowerCase() === 'microsoft.app/containerapps');
  const sync = all.filter(isSync);
  const answering = all.filter((r) => !isSync(r));
  expect(sync).toHaveLength(1);
  expect(answering).toHaveLength(1);
  return { answering: answering[0], sync: sync[0] };
};

describe('sync copy defaults invariant', () => {
  it('names the settings the defaults come from', () => {
    expect(DEFAULT_DENY_ENV_VAR_NAMES).toEqual(
      expect.arrayContaining(['DEFAULT_MAIL_DENY_FOLDERS', 'DEFAULT_SHAREPOINT_DENY_PATHS', 'DEFAULT_BLOCKED_SENSITIVITY_LABELS']),
    );
  });

  it.each(['main.sync-copy', 'container-app.sync-copy'])('%s: the sync copy carries the answering app\'s defaults', (name) => {
    const { answering, sync } = apps(name);
    expect(defaults(sync)).toEqual(defaults(answering));
    // Plain values only: a default is configuration, not a secret.
    for (const e of defaults(sync)) expect(e.secretRef).toBeUndefined();
  });

  it('main.bicep\'s mail folder defaults reach the sync copy', () => {
    // Not vacuous: the template that sets a default hands it to both apps.
    const { sync } = apps('main.sync-copy');
    expect(defaults(sync)).toEqual([{ name: 'DEFAULT_MAIL_DENY_FOLDERS', value: 'Finance,HR,Legal,IR,Management' }]);
  });

  it('turning syncCopy on leaves the answering app\'s defaults as they were', () => {
    for (const t of ['main', 'container-app']) {
      const before = snapshot(`${t}.default`).predictedResources.filter(
        (r) => r.type.toLowerCase() === 'microsoft.app/containerapps',
      );
      expect(before).toHaveLength(1);
      expect(defaults(apps(`${t}.sync-copy`).answering)).toEqual(defaults(before[0]));
    }
  });

  // The source half: a default named anywhere but the one shared value would
  // reach one app and not the other.
  const templates = readdirSync(join(root, 'infra')).filter((f) => f.endsWith('.bicep'));

  it.each(templates)('infra/%s names a default setting only inside defaultDenyEnv', (file) => {
    const src = read(join('infra', file))
      .split('\n')
      .filter((l) => !/^\s*\/\//.test(l))
      .join('\n');
    const shared = src.match(/^var defaultDenyEnv = \[[^\]]*\]$/m)?.[0] ?? '';
    const rest = src.replace(shared, '');
    for (const v of DEFAULT_DENY_ENV_VAR_NAMES) expect(rest).not.toContain(v);
  });

  it.each(['main.bicep', 'container-app.bicep'])('infra/%s passes defaultDenyEnv to both apps', (file) => {
    const src = read(join('infra', file));
    expect(src).toMatch(/^var defaultDenyEnv = \[/m);
    expect(src).toMatch(/^\s*\], (searchByMeaningIndexEnv, )?defaultDenyEnv\)$/m);
    expect(src).toMatch(/^\s*defaultDenyEnv: defaultDenyEnv$/m);
  });

  it('infra/sync-copy.bicep adds the defaults it is given to its env', () => {
    const src = read(join('infra', 'sync-copy.bicep'));
    expect(src).toMatch(/^param defaultDenyEnv array$/m);
    expect(src).toMatch(/^\s*\], dailyOperationsEnv, writerEnv, defaultDenyEnv\)$/m);
  });
});
