/**
 * Zone-redundancy invariant.
 *
 * A deployment can create its Container Apps environment zone-redundant, in a
 * virtual network, by passing `zoneRedundant=true` to either template
 * (docs/zone-redundancy.md). The option is off by default, and off must deploy
 * exactly what the templates deployed before it existed: no network, and the
 * environment's properties untouched. Azure fixes zone redundancy when the
 * environment is created, so a default that drifted would either fail on every
 * existing install or quietly build networks nobody asked for.
 */
import { readFileSync } from 'fs';
import { join } from 'path';

const root = join(__dirname, '..', '..');
const read = (p: string): string => readFileSync(join(root, p), 'utf8');

const templates = ['infra/main.bicep', 'infra/container-app.bicep'];

describe('zone-redundancy invariant', () => {
  it.each(templates)('%s takes zoneRedundant as a parameter defaulting to false', (file) => {
    expect(read(file)).toMatch(/^param zoneRedundant bool = false$/m);
  });

  it.each(templates)('%s keeps the default environment and app names', (file) => {
    const src = read(file);
    expect(src).toMatch(/^param environmentName string = '\$\{appName\}-env'$/m);
    expect(src).toMatch(/^param containerAppName string = appName$/m);
  });

  it.each(templates)('%s creates the virtual network only when asked', (file) => {
    const src = read(file);
    const vnets = [...src.matchAll(/^resource \w+ 'Microsoft\.Network\/virtualNetworks@[^']+' = (.*)$/gm)];
    expect(vnets).toHaveLength(1);
    expect(vnets[0][1]).toBe('if (zoneRedundant) {');
  });

  it.each(templates)('%s adds network settings to the environment only when asked', (file) => {
    const src = read(file);
    // No literal zoneRedundant value survives anywhere: the parameter drives it.
    expect(src).not.toMatch(/zoneRedundant:\s*(true|false)/);
    expect(src).toMatch(/^\s*zoneRedundant: zoneRedundant$/m);
    expect(src).toMatch(/^var caeNetworkProperties = zoneRedundant \? \{$/m);
    expect(src).toMatch(/^\} : \{\}$/m);
    expect(src).toMatch(/^\s*properties: union\(caeBaseProperties, caeNetworkProperties\)$/m);
    // vnetConfiguration appears once, inside the conditional block.
    expect([...src.matchAll(/vnetConfiguration:/g)]).toHaveLength(1);
  });

  it('both templates declare the option identically', () => {
    const block = (src: string): string => {
      const from = src.indexOf('// ── Companion service subnets (companionSubnets option only)');
      const end = '  properties: union(caeBaseProperties, caeNetworkProperties)\n}\n';
      const to = src.indexOf(end) + end.length;
      expect(from).toBeGreaterThan(0);
      expect(to).toBeGreaterThan(from);
      return src.slice(from, to);
    };
    const [main, app] = templates.map(read);
    expect(block(app)).toBe(block(main));
  });
});
