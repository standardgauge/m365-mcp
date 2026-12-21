// The contract's version. Every request and every answer carries it in a field
// named `contract`.
//
// The major number changes when a message changes in a way an older side
// can't read: a field removed or renamed, a new required field, a narrower
// range. The minor number changes for anything an older side can safely ignore
// receiving, such as a new call or a new refusal code it will never be sent.
// The patch number changes for wording and tests only.
//
// A side refuses a request whose major number differs from its own, with the
// refusal code `version_unsupported`.

export const CONTRACT_VERSION = '7.1.0';

const SEMVER = /^(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})$/;

export interface Version {
  readonly major: number;
  readonly minor: number;
  readonly patch: number;
}

export function parseVersion(text: string): Version | null {
  const m = SEMVER.exec(text);
  if (m === null) return null;
  return { major: Number(m[1]), minor: Number(m[2]), patch: Number(m[3]) };
}

/** True when a side built on `ours` can read a message stamped `theirs`. */
export function isCompatible(theirs: string, ours: string = CONTRACT_VERSION): boolean {
  const a = parseVersion(theirs);
  const b = parseVersion(ours);
  return a !== null && b !== null && a.major === b.major;
}

/**
 * For the side that copied this kit in: throws unless the copy is the version
 * it was built against. Call it from a test, so a copy updated without the
 * code that uses it fails the build.
 */
export function expectContractVersion(expected: string): void {
  if (expected !== CONTRACT_VERSION) {
    throw new Error(`contract kit is ${CONTRACT_VERSION}, built against ${expected}`);
  }
}

export const VERSION_PATTERN = SEMVER;
