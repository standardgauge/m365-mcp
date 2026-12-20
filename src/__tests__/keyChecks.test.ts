/**
 * The templates check application keys the way the code reads them.
 *
 * The runtime decodes a key trimmed and in either case
 * (src/services/indexGrants/config.ts), so the templates' refusal of a grant
 * key equal to a session store key has to compare the same way: `AA…` and
 * `aa…` are one key. And a grant key the sync copy can't decode must not
 * deploy. Both checks live in infra/key-checks.bicep. bicep snapshot leaves a
 * @secure() parameter unknown, so a template's own snapshot can't show them
 * refusing anything; infra/snapshots/key-checks evaluates the same functions
 * over fixed cases, and CI's Template Snapshots job fails if that evaluation
 * changes. These tests hold the results, the cases and the templates' use of
 * the functions together.
 */
import { readFileSync } from 'fs';
import { join } from 'path';

const root = join(__dirname, '..', '..');
const read = (path: string): string => readFileSync(join(root, path), 'utf8');

interface Result { label: string; want: boolean; got: boolean }
const snapshot = JSON.parse(read('infra/snapshots/key-checks.snapshot.json'));
const results = (name: string): Result[] => snapshot.outputs[name];

describe('infra/key-checks.bicep, evaluated', () => {
  it.each(['hexResults', 'sameResults'])('%s: every case comes out as wanted', (name) => {
    const rows = results(name);
    expect(rows.length).toBeGreaterThan(0);
    for (const row of rows) expect({ label: row.label, got: row.got }).toEqual({ label: row.label, got: row.want });
  });

  it('isHexKey covers accepted forms and each kind of malformed key', () => {
    const labels = results('hexResults').map((r) => `${r.label}:${r.want}`);
    expect(labels).toEqual(expect.arrayContaining([
      'lower-case hex:true', 'upper-case hex:true', 'surrounding whitespace:true',
      'empty:false', 'not hex at all:false', 'short (31 bytes):false',
      'odd length (65 chars):false', 'long (33 bytes):false', 'one non-hex character:false',
    ]));
  });

  it('sameKey treats case and surrounding whitespace as the same key', () => {
    const labels = results('sameResults').map((r) => `${r.label}:${r.want}`);
    expect(labels).toEqual(expect.arrayContaining([
      'differ only in case:true', 'differ only in surrounding whitespace:true', 'different keys:false',
    ]));
  });
});

describe('the templates use those checks', () => {
  it.each(['infra/main.bicep', 'infra/container-app.bicep'])('%s refuses a grant key that decodes to either session store key', (path) => {
    const src = read(path);
    expect(src).toMatch(/^import \{ sameKey \} from 'key-checks\.bicep'$/m);
    expect(src).toContain(
      "indexGrantKey: (sameKey(mcpIndexGrantKey, mcpSessionHmacKey) || sameKey(mcpIndexGrantKey, mcpDataEncryptionKey)) ? fail(",
    );
    // No raw string comparison of the grant key is left behind.
    expect(src).not.toMatch(/mcpIndexGrantKey\s*==/);
  });

  it('infra/sync-copy.bicep writes the grant key only when isHexKey accepts it', () => {
    const src = read('infra/sync-copy.bicep');
    expect(src).toMatch(/^import \{ isHexKey \} from 'key-checks\.bicep'$/m);
    expect(src).toContain('value: isHexKey(indexGrantKey) ? indexGrantKey : fail(');
  });

  it('the sync-copy snapshots use a grant key isHexKey accepts', () => {
    for (const name of ['main.sync-copy', 'container-app.sync-copy']) {
      expect(read(`infra/snapshots/${name}.bicepparam`)).toMatch(/^param mcpIndexGrantKey = '[0-9a-f]{64}'/m);
    }
  });
});
