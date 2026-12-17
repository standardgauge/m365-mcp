/**
 * Minimum-replica invariant.
 *
 * A deployment chooses how many replicas stay running with the Bicep
 * `minReplicas` parameter, or on an existing app with `az containerapp update
 * --min-replicas` (docs/operations-runbook.md, Scaling). The default stays 1 so
 * nothing changes for a deployment that does not opt in. Nothing applies Bicep
 * on deploy, so the deploy paths must leave the app's scale settings alone:
 * a deploy that wrote `minReplicas` back would silently undo the choice.
 */
import { readFileSync, readdirSync } from 'fs';
import { join } from 'path';

const root = join(__dirname, '..', '..');
const read = (p: string): string => readFileSync(join(root, p), 'utf8');

// Discovered by content, as in containerPortInvariant.test.ts. The sync copy
// (infra/sync-copy.bicep) is left out: it runs exactly one replica whatever
// minReplicas says, which the test at the end holds.
const bicep = readdirSync(join(root, 'infra'))
  .filter((f) => f.endsWith('.bicep') && f !== 'sync-copy.bicep')
  .map((f) => join('infra', f))
  .filter((f) => /^\s*scale:\s*\{/m.test(read(f)));

const deployScripts = [
  ...readdirSync(join(root, '.github', 'workflows'))
    .filter((f) => /\.ya?ml$/.test(f))
    .map((f) => join('.github', 'workflows', f)),
  ...readdirSync(join(root, 'infra'))
    .filter((f) => f.endsWith('.sh'))
    .map((f) => join('infra', f)),
].filter((f) => /az containerapp update/.test(read(f)));

describe('minReplicas invariant', () => {
  it('at least one Bicep file declares a Container App scale block', () => {
    expect(bicep.length).toBeGreaterThan(0);
  });

  it.each(bicep)('%s takes minReplicas as a parameter defaulting to 1', (file) => {
    const src = read(file);
    expect(src).toMatch(/^param minReplicas int = 1$/m);
    // The scale block reads the parameter, raised to 2 only when the
    // deployment asks for a zone-redundant environment (docs/zone-redundancy.md).
    expect(src).toMatch(
      /^var effectiveMinReplicas = zoneRedundant \? max\(minReplicas, 2\) : minReplicas$/m,
    );
    const uses = [...src.matchAll(/^\s*minReplicas:\s*(\S+)/gm)].map((m) => m[1]);
    expect(uses.length).toBeGreaterThan(0);
    for (const u of uses) expect(u).toBe('effectiveMinReplicas');
  });

  it.each(bicep)('%s cannot ask for more replicas than maxReplicas allows', (file) => {
    const src = read(file);
    const min = src.match(/@minValue\((\d+)\)\s*\n\s*@maxValue\((\d+)\)\s*\nparam minReplicas /);
    expect(min).not.toBeNull();
    expect(Number(min![1])).toBeGreaterThanOrEqual(1);
    const max = [...src.matchAll(/^\s*maxReplicas:\s*(\d+)/gm)].map((m) => Number(m[1]));
    expect(max.length).toBeGreaterThan(0);
    for (const m of max) expect(Number(min![2])).toBeLessThanOrEqual(m);
  });

  it('there is at least one deploy path to check', () => {
    expect(deployScripts.length).toBeGreaterThan(0);
  });

  it.each(deployScripts)('%s leaves the app scale settings alone', (file) => {
    // Comments may talk about scale; commands may not set it.
    const commands = read(file)
      .split('\n')
      .filter((l) => !/^\s*#/.test(l))
      .join('\n');
    expect(commands).not.toMatch(/--min-replicas|--max-replicas|--scale-rule|--yaml\b/);
    expect(commands).not.toMatch(/\bscale\b/i);
  });

  it('the sync copy runs exactly one replica', () => {
    const src = read(join('infra', 'sync-copy.bicep'));
    expect([...src.matchAll(/^\s*minReplicas:\s*(\S+)/gm)].map((m) => m[1])).toEqual(['1']);
    expect([...src.matchAll(/^\s*maxReplicas:\s*(\S+)/gm)].map((m) => m[1])).toEqual(['1']);
  });
});
