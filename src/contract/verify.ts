// The kit's manifest: its version and a SHA-256 of every file in it. A side
// that copies the kit in checks its copy against the manifest, so a local edit
// to the contract fails its build instead of drifting quietly.
//
//   import { verifyKit } from './contract/verify';
//   expect(verifyKit(join(__dirname, '..', 'contract'))).toEqual([]);
//
// Line endings are normalised before hashing, so a checkout that rewrites them
// still matches.

import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, relative, sep } from 'node:path';

import { CONTRACT_VERSION } from './version';

export const MANIFEST_FILE = 'manifest.json';

export interface Manifest {
  readonly version: string;
  /** Path inside the kit, with forward slashes, to the file's SHA-256 in hex. */
  readonly files: Record<string, string>;
}

function listFiles(dir: string): string[] {
  const out: string[] = [];
  // eslint-disable-next-line security/detect-non-literal-fs-filename -- walks the kit's own folder
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const path = join(dir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name !== '__tests__' && entry.name !== 'node_modules') out.push(...listFiles(path));
    } else if (entry.isFile() && entry.name !== MANIFEST_FILE) {
      out.push(path);
    }
  }
  return out;
}

export function computeManifest(dir: string): Manifest {
  const files: Record<string, string> = {};
  for (const path of listFiles(dir).sort()) {
    // eslint-disable-next-line security/detect-non-literal-fs-filename -- a file inside the kit's own folder
    const text = readFileSync(path, 'utf8').replace(/\r\n/g, '\n');
    const name = relative(dir, path).split(sep).join('/');
    Object.defineProperty(files, name, { value: createHash('sha256').update(text).digest('hex'), enumerable: true });
  }
  return { version: CONTRACT_VERSION, files };
}

/** Problems with the kit at `dir` against its manifest, or an empty list. */
export function verifyKit(dir: string): string[] {
  let stored: Manifest;
  try {
    // eslint-disable-next-line security/detect-non-literal-fs-filename -- the kit's own manifest
    stored = JSON.parse(readFileSync(join(dir, MANIFEST_FILE), 'utf8')) as Manifest;
  } catch {
    return ['manifest.json is missing or unreadable'];
  }
  const actual = computeManifest(dir);
  const problems: string[] = [];
  if (stored.version !== actual.version) problems.push('the manifest version is not the kit version');
  const want = new Map(Object.entries(stored.files));
  const have = new Map(Object.entries(actual.files));
  for (const [name, hash] of want) {
    if (!have.has(name)) problems.push(`missing: ${name}`);
    // eslint-disable-next-line security/detect-possible-timing-attacks -- hashes of the kit's own files, not a secret
    else if (have.get(name) !== hash) problems.push(`changed: ${name}`);
  }
  for (const name of have.keys()) if (!want.has(name)) problems.push(`not in the manifest: ${name}`);
  return problems;
}

/** Rewrites the manifest. For the repository that owns the kit, after a change and a version bump. */
export function writeManifest(dir: string): void {
  // eslint-disable-next-line security/detect-non-literal-fs-filename -- the kit's own manifest
  writeFileSync(join(dir, MANIFEST_FILE), `${JSON.stringify(computeManifest(dir), null, 2)}\n`);
}
