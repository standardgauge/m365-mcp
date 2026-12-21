/**
 * Application keys are validated at startup, not on first use.
 *
 * credentialCrypto used to read MCP_SESSION_HMAC_KEY and MCP_DATA_ENCRYPTION_KEY
 * lazily, so an instance missing one booted, passed /health, and failed on the
 * first session write. The image's CMD now runs dist/startup/checkKeys.js ahead
 * of the Functions host; these tests hold the validator, the check's exit code,
 * and the Dockerfile wiring together.
 */
import { readFileSync } from 'fs';
import { join } from 'path';
import { randomBytes } from 'crypto';
import {
  cryptoKeyProblems,
  isCryptoConfigured,
  requireCryptoConfigured,
  hashSessionToken,
} from '../services/credentialCrypto.js';
import { runStartupKeyCheck } from '../startup/checkKeys.js';

const HMAC = 'MCP_SESSION_HMAC_KEY';
const DEK = 'MCP_DATA_ENCRYPTION_KEY';
const goodKey = (): string => randomBytes(32).toString('hex');
const validEnv = (): NodeJS.ProcessEnv => ({ [HMAC]: goodKey(), [DEK]: goodKey() });

function check(env: NodeJS.ProcessEnv): { code: number; output: string } {
  const lines: string[] = [];
  const code = runStartupKeyCheck(env, (l) => lines.push(l));
  return { code, output: lines.join('\n') };
}

describe('application key validation', () => {
  it('accepts two 64-hex-char keys', () => {
    expect(cryptoKeyProblems(validEnv())).toEqual([]);
    expect(isCryptoConfigured(validEnv())).toBe(true);
    expect(() => requireCryptoConfigured(validEnv())).not.toThrow();
  });

  it('accepts upper-case hex and ignores surrounding whitespace', () => {
    const env = { [HMAC]: `  ${goodKey().toUpperCase()}\n`, [DEK]: `${goodKey()}\r\n` };
    expect(cryptoKeyProblems(env)).toEqual([]);
  });

  describe.each([HMAC, DEK])('%s', (name) => {
    const withKey = (value: string | undefined): NodeJS.ProcessEnv => {
      const env = validEnv();
      if (value === undefined) delete env[name];
      else env[name] = value;
      return env;
    };

    it.each([
      ['missing', undefined, /is not set/],
      ['empty', '', /is not set/],
      ['whitespace only', '   \n', /is not set/],
      ['short (16 bytes)', randomBytes(16).toString('hex'), /exactly 32 bytes .* got 32 hex chars/],
      ['long (33 bytes)', randomBytes(33).toString('hex'), /exactly 32 bytes .* got 66 hex chars/],
      // Buffer.from(hex, 'hex') silently drops a trailing odd nibble, so this
      // used to decode to a valid-looking 32 bytes.
      ['odd length (65 chars)', `${goodKey()}a`, /exactly 32 bytes .* got 65 hex chars/],
      // ...and stops at the first non-hex character, so junk after a good key
      // also used to pass.
      ['valid key with junk appended', `${goodKey()}zz`, /non-hex characters/],
      ['non-hex characters', 'g'.repeat(64), /non-hex characters/],
      ['base64 instead of hex', randomBytes(32).toString('base64'), /non-hex characters/],
      ['interior whitespace', `${goodKey().slice(0, 32)} ${goodKey().slice(0, 32)}`, /non-hex characters/],
    ])('rejects a %s key', (_label, value, pattern) => {
      const env = withKey(value);
      const problems = cryptoKeyProblems(env);
      expect(problems).toHaveLength(1);
      expect(problems[0]).toMatch(new RegExp(`^${name} `));
      expect(problems[0]).toMatch(pattern);
      expect(isCryptoConfigured(env)).toBe(false);
      expect(() => requireCryptoConfigured(env)).toThrow(pattern);
    });

    it('never echoes key material in the error', () => {
      const secret = `${goodKey()}zz`;
      const [problem] = cryptoKeyProblems(withKey(secret));
      expect(problem).not.toContain(secret.slice(0, 64));
    });
  });

  it('reports both keys at once when both are bad', () => {
    const problems = cryptoKeyProblems({});
    expect(problems).toHaveLength(2);
    expect(problems[0]).toMatch(/^MCP_SESSION_HMAC_KEY env var is not set/);
    expect(problems[1]).toMatch(/^MCP_DATA_ENCRYPTION_KEY env var is not set/);
  });

  it('the lazy path rejects what the startup check rejects', () => {
    const saved = process.env[HMAC];
    try {
      process.env[HMAC] = `${goodKey()}a`;
      expect(() => hashSessionToken('t')).toThrow(/got 65 hex chars/);
    } finally {
      if (saved === undefined) delete process.env[HMAC];
      else process.env[HMAC] = saved;
    }
  });
});

describe('startup key check', () => {
  it('exits 0 with valid keys', () => {
    const { code, output } = check(validEnv());
    expect(code).toBe(0);
    expect(output).toMatch(/validated/);
  });

  it.each([
    ['missing', {}],
    ['short', { [HMAC]: randomBytes(16).toString('hex'), [DEK]: goodKey() }],
    ['malformed', { [HMAC]: goodKey(), [DEK]: 'not-a-key' }],
  ])('exits non-zero when a key is %s, naming the key', (_label, env) => {
    const { code, output } = check(env as NodeJS.ProcessEnv);
    expect(code).toBe(1);
    expect(output).toMatch(/FATAL: MCP_(SESSION_HMAC|DATA_ENCRYPTION)_KEY/);
    expect(output).toMatch(/Refusing to start/);
  });
});

describe('the image runs the key check before the host', () => {
  const root = join(__dirname, '..', '..');

  it.each(['Dockerfile', 'Dockerfile.backend.dev'])('%s', (file) => {
    const dockerfile = readFileSync(join(root, file), 'utf8');
    const cmds = dockerfile.match(/^CMD .*$/gm) ?? [];
    expect(cmds).toEqual([
      'CMD ["/bin/sh", "-c", "node dist/startup/checkKeys.js && exec /opt/startup/start_nonappservice.sh"]',
    ]);
    // No ENTRYPOINT that would turn the CMD into arguments of something else.
    expect(dockerfile).not.toMatch(/^ENTRYPOINT /m);
  });

  it('the build compiles src/startup so dist/startup/checkKeys.js exists', () => {
    const tsconfig = JSON.parse(readFileSync(join(root, 'tsconfig.json'), 'utf8'));
    expect(tsconfig.include).toContain('src/startup/**/*');
    expect(tsconfig.compilerOptions.outDir).toBe('dist');
    expect(tsconfig.compilerOptions.rootDir).toBe('src');
  });
});

describe('run mode at startup', () => {
  // What infra/sync-copy.bicep gives the sync app besides the grant key.
  const grantSettings: NodeJS.ProcessEnv = {
    AZURE_TENANT_ID: '00000000-0000-0000-0000-000000007e17',
    MCP_INDEX_GRANT_CLIENT_ID: '00000000-0000-0000-0000-00000000960e',
    MCP_INDEX_GRANT_CLIENT_SECRET: 'placeholder-not-a-secret',
    MCP_INDEX_MAIL_WINDOW_DAYS: '365',
  };
  const syncEnv = (grantKey: string | undefined): NodeJS.ProcessEnv => {
    const env: NodeJS.ProcessEnv = { MCP_RUN_MODE: 'sync', MCP_INDEX_GRANTS_ENABLED: 'true', ...grantSettings };
    if (grantKey !== undefined) env.MCP_INDEX_GRANT_KEY = grantKey;
    return env;
  };

  it('lets the sync copy start with the grant key and no session store key', () => {
    const { code, output } = check(syncEnv(goodKey()));
    expect(code).toBe(0);
    expect(output).toMatch(/MCP_RUN_MODE is sync: grant key and grant settings validated/);
  });

  it('accepts the grant key in upper case with surrounding whitespace, as grantKey() does', () => {
    expect(check(syncEnv(`  ${goodKey().toUpperCase()}\n`)).code).toBe(0);
  });

  // A copy that can't decode its grant key opens no grant and reads no cursor,
  // so it must not become ready.
  it.each([
    ['missing', undefined],
    ['empty', ''],
    ['not hex', 'foo'],
    ['short (31 bytes)', randomBytes(31).toString('hex')],
    ['long (33 bytes)', randomBytes(33).toString('hex')],
    ['valid key with junk appended', `${goodKey()}zz`],
    ['base64 instead of hex', randomBytes(32).toString('base64')],
  ])('refuses the sync copy with a %s grant key', (_label, value) => {
    const { code, output } = check(syncEnv(value));
    expect(code).toBe(1);
    expect(output).toMatch(/FATAL: Index grant refused \(misconfigured\): MCP_INDEX_GRANT_KEY must be 32 random bytes/);
    expect(output).toMatch(/Refusing to start/);
  });

  it('refuses the sync copy when the grant key is a session store key', () => {
    const key = goodKey();
    const { code, output } = check({ ...syncEnv(key.toUpperCase()), [DEK]: key });
    expect(code).toBe(1);
    expect(output).toMatch(/must not be the same key as MCP_DATA_ENCRYPTION_KEY/);
  });

  // openGrantForSync refuses every open as `misconfigured` without these, so a
  // copy missing one must not become ready either.
  it.each([
    ['AZURE_TENANT_ID', undefined, /AZURE_TENANT_ID, MCP_INDEX_GRANT_CLIENT_ID and MCP_INDEX_GRANT_CLIENT_SECRET are required/],
    ['MCP_INDEX_GRANT_CLIENT_ID', undefined, /AZURE_TENANT_ID, MCP_INDEX_GRANT_CLIENT_ID and MCP_INDEX_GRANT_CLIENT_SECRET are required/],
    ['MCP_INDEX_GRANT_CLIENT_SECRET', '  ', /AZURE_TENANT_ID, MCP_INDEX_GRANT_CLIENT_ID and MCP_INDEX_GRANT_CLIENT_SECRET are required/],
    ['MCP_INDEX_MAIL_WINDOW_DAYS', undefined, /MCP_INDEX_MAIL_WINDOW_DAYS must be a whole number of days from 1 to 3650/],
    ['MCP_INDEX_MAIL_WINDOW_DAYS', '0', /MCP_INDEX_MAIL_WINDOW_DAYS must be a whole number of days from 1 to 3650/],
    ['MCP_INDEX_MAIL_WINDOW_DAYS', '3651', /MCP_INDEX_MAIL_WINDOW_DAYS must be a whole number of days from 1 to 3650/],
    ['MCP_INDEX_GRANT_DAILY_OPERATIONS', '0', /MCP_INDEX_GRANT_DAILY_OPERATIONS must be a positive whole number/],
  ])('refuses the sync copy with %s set to %p', (name, value, message) => {
    const env = syncEnv(goodKey());
    if (value === undefined) delete env[name];
    else env[name] = value;
    const { code, output } = check(env);
    expect(code).toBe(1);
    expect(output).toMatch(message);
    expect(output).toMatch(/Refusing to start/);
  });

  it('refuses the sync copy when the grant registration is the sign-in registration', () => {
    const { code, output } = check({ ...syncEnv(goodKey()), AZURE_CLIENT_ID: grantSettings.MCP_INDEX_GRANT_CLIENT_ID!.toUpperCase() });
    expect(code).toBe(1);
    expect(output).toMatch(/must be a separate registration/);
  });

  it('never echoes the grant client secret in the refusal', () => {
    const env = syncEnv(goodKey());
    delete env.MCP_INDEX_MAIL_WINDOW_DAYS;
    expect(check(env).output).not.toContain('placeholder-not-a-secret');
  });

  it('never echoes the grant key in the refusal', () => {
    const secret = `${goodKey()}zz`;
    const { output } = check(syncEnv(secret));
    expect(output).not.toContain(secret.slice(0, 64));
  });

  // Threat review C10: with the feature off, the image refuses to start as a sync copy.
  it.each([undefined, '', 'false', '1', 'yes'])('refuses the sync copy while index grants are off (%p)', (value) => {
    const env: NodeJS.ProcessEnv = { ...validEnv(), MCP_RUN_MODE: 'sync' };
    if (value !== undefined) env.MCP_INDEX_GRANTS_ENABLED = value;
    const { code, output } = check(env);
    expect(code).toBe(1);
    expect(output).toMatch(/FATAL: MCP_RUN_MODE is sync but MCP_INDEX_GRANTS_ENABLED is not true/);
  });

  it('grants off leaves the answering copy unchanged', () => {
    expect(check({ ...validEnv(), MCP_RUN_MODE: 'answer' }).code).toBe(0);
    expect(check({ ...validEnv(), MCP_RUN_MODE: 'answer', MCP_INDEX_GRANTS_ENABLED: 'false' }).code).toBe(0);
  });

  it('still requires the keys in the answering copy, named or by default', () => {
    expect(check({ MCP_RUN_MODE: 'answer' }).code).toBe(1);
    expect(check({ MCP_RUN_MODE: '' }).code).toBe(1);
    expect(check({ ...validEnv(), MCP_RUN_MODE: 'answer' }).code).toBe(0);
  });

  it.each(['Sync', 'sync-only', 'both'])('refuses an unknown mode %p even with valid keys', (value) => {
    const { code, output } = check({ ...validEnv(), MCP_RUN_MODE: value });
    expect(code).toBe(1);
    expect(output).toMatch(/FATAL: MCP_RUN_MODE is '.*'/);
  });
});
