#!/usr/bin/env node
/**
 * sync-identity-check.js: the sync copy's identity stays off the answering app.
 *
 * The sync copy (infra/sync-copy.bicep, docs/sync-copy.md) has a managed
 * identity of its own, the one an administrator later grants sites to through
 * a Graph application permission. The point of running it as a separate app is
 * that nothing which answers people ever holds that identity, or any other way
 * to read Microsoft 365 without a person's sign-in. This check holds that in
 * the templates, so a change that breaks it fails CI rather than a review:
 *
 *   1. The sync identity is declared in infra/sync-copy.bicep and nowhere else,
 *      and no other template reads its id or principal back from the module.
 *   2. Every other Container App in infra/ (the answering app) carries only the
 *      identities it carried before: the image-pull identity, the runtime
 *      identity and its system-assigned identity. Every `identity:` it names,
 *      on a registry or a Key Vault reference, is one of those.
 *   3. No template other than the sync module grants or declares a Graph
 *      application permission: no Microsoft Graph Bicep resource, app role
 *      assignment, required resource access or Graph app id, and no deployment
 *      script anywhere, since one could grant a permission out of sight. In the
 *      sync module a Graph resource is allowed only if its principal is the
 *      sync identity.
 *   4. The sync app itself has no ingress, no secrets, MCP_RUN_MODE=sync, the
 *      host's landing page off, and only the image-pull identity and its own.
 *   5. The templates that deploy it do so only behind `syncCopy`, which
 *      defaults to false.
 *
 * It reads Bicep source, with comments and string contents taken into account,
 * not compiled ARM, so it needs no Bicep CLI. The checks are a function over
 * file contents, so src/__tests__/syncIdentityCheck.test.ts can run them
 * against deliberately broken copies of the templates as well as the real ones.
 *
 *   node scripts/sync-identity-check.js            # checks infra/*.bicep
 */
'use strict';

const fs = require('fs');
const path = require('path');

const SYNC_MODULE = 'sync-copy.bicep';
const SYNC_IDENTITY_SYMBOL = 'syncIdentity';
const SYNC_IDENTITY_OUTPUTS = ['identityPrincipalId', 'identityClientId'];

// What the answering app may carry. Its identities as declared today.
const ANSWERING_IDENTITY_TYPES = ['SystemAssigned, UserAssigned', 'SystemAssigned', 'UserAssigned'];
const ANSWERING_USER_IDENTITIES = ['${acrPullIdentity.id}', '${runtimeIdentity.id}'];
const ANSWERING_IDENTITY_REFS = ['acrPullIdentity.id', 'runtimeIdentity.id', "'system'"];

const SYNC_USER_IDENTITIES = ['${acrPullIdentityId}', '${syncIdentity.id}'];

const GRAPH_APP_ID = '00000003-0000-0000-c000-000000000000';

/**
 * Bicep source with comments blanked and the text of string literals replaced
 * by `x`, keeping every offset and newline, so the result lines up with the
 * source character for character. Interpolations inside strings stay as code,
 * so `'${runtimeIdentity.id}'` still shows its reference, while a brace or a
 * keyword inside a string or a comment no longer counts.
 */
function lex(src) {
  let out = '';
  let i = 0;
  const n = src.length;

  function readString() {
    // At a quote. Multi-line strings ('''...''') have no escapes or interpolation.
    if (src.startsWith("'''", i)) {
      const end = src.indexOf("'''", i + 3);
      const stop = end === -1 ? n : end + 3;
      out += src.slice(i, stop).replace(/[^\n]/g, ' ');
      i = stop;
      return;
    }
    out += "'";
    i += 1;
    while (i < n) {
      const c = src[i];
      if (c === '\\') {
        out += '  ';
        i += 2;
      } else if (c === "'") {
        out += "'";
        i += 1;
        return;
      } else if (c === '$' && src[i + 1] === '{') {
        out += '${';
        i += 2;
        readCode('}');
        out += '}';
        i += 1;
      } else {
        out += c === '\n' ? '\n' : 'x';
        i += 1;
      }
    }
  }

  function readCode(closer) {
    let depth = 0;
    while (i < n) {
      const c = src[i];
      if (c === '/' && src[i + 1] === '/') {
        while (i < n && src[i] !== '\n') {
          out += ' ';
          i += 1;
        }
      } else if (c === '/' && src[i + 1] === '*') {
        const end = src.indexOf('*/', i + 2);
        const stop = end === -1 ? n : end + 2;
        out += src.slice(i, stop).replace(/[^\n]/g, ' ');
        i = stop;
      } else if (c === "'") {
        readString();
      } else {
        if (closer && c === '{') depth += 1;
        if (closer && c === closer) {
          if (depth === 0) return;
          depth -= 1;
        }
        out += c;
        i += 1;
      }
    }
  }

  readCode(null);
  return out;
}

/** The text from the `{` at `open` to its matching `}`, in lexed code. */
function block(code, open) {
  let depth = 0;
  for (let j = open; j < code.length; j += 1) {
    if (code[j] === '{') depth += 1;
    else if (code[j] === '}') {
      depth -= 1;
      if (depth === 0) return { start: open, end: j + 1 };
    }
  }
  return { start: open, end: code.length };
}

/**
 * Every `resource` and `module` declaration: symbol, type or path, whether it
 * is `existing`, its condition, and its body in both lexed code and source.
 */
function declarations(src) {
  const code = lex(src);
  const found = [];
  const re = /^\s*(resource|module)\s+(\w+)\s+'/gm;
  let m;
  while ((m = re.exec(code)) !== null) {
    const quote = m.index + m[0].length - 1;
    const close = src.indexOf("'", quote + 1);
    const target = src.slice(quote + 1, close);
    const brace = code.indexOf('{', close);
    const head = code.slice(close + 1, brace);
    const { start, end } = block(code, brace);
    found.push({
      kind: m[1],
      symbol: m[2],
      type: m[1] === 'resource' ? target.split('@')[0] : null,
      path: m[1] === 'module' ? target : null,
      existing: /\bexisting\b/.test(head),
      condition: (head.match(/=\s*if\s*\((.*)\)/) || [])[1] || null,
      code: code.slice(start, end),
      src: src.slice(start, end),
      line: src.slice(0, m.index).split('\n').length + 1,
    });
  }
  return { code, found };
}

/** The `identity: { ... }` object at the top level of a resource body, as source. */
function identityBlock(decl) {
  const at = decl.code.search(/\n\s*identity:\s*\{/);
  if (at === -1) return null;
  const open = decl.code.indexOf('{', at);
  const { start, end } = block(decl.code, open);
  return { code: decl.code.slice(start, end), src: decl.src.slice(start, end) };
}

/** Keys of identity.userAssignedIdentities, as written in source. */
function userIdentityKeys(identity) {
  const at = identity.code.search(/userAssignedIdentities:\s*\{/);
  if (at === -1) return [];
  const open = identity.code.indexOf('{', at);
  const { start, end } = block(identity.code, open);
  const body = identity.src.slice(start + 1, end - 1);
  const keys = [];
  // One entry per line in this codebase: `'<key>': {}` or `<symbol>: {}`.
  for (const line of body.split('\n')) {
    const t = line.replace(/\/\/.*$/, '').trim();
    if (!t) continue;
    const k = t.match(/^'(.*)'\s*:/) || t.match(/^([\w.]+)\s*:/);
    keys.push(k ? k[1] : t);
  }
  return keys;
}

/** Every `identity: <expr>` that is not the identity object itself. */
function identityRefs(decl) {
  return [...decl.code.matchAll(/\bidentity:\s*([^\s{][^\n]*)/g)].map((m) => {
    const expr = m[1].trimEnd();
    const off = m.index + m[0].indexOf(expr);
    return decl.src.slice(off, off + expr.length);
  });
}

function identityType(identity) {
  const m = identity.src.match(/\btype:\s*'([^']*)'/);
  return m ? m[1] : null;
}

const GRAPH_PATTERNS = [
  [/\bMicrosoft\.Graph\//, 'a Microsoft Graph Bicep resource'],
  [/\bextension\s+(microsoftGraph\w*|'br:mcr\.microsoft\.com\/bicep\/extensions\/microsoftgraph)/i, 'the Microsoft Graph Bicep extension'],
  [/appRoleAssign/i, 'an app role assignment'],
  [/\brequiredResourceAccess\b/, 'required resource access on an app registration'],
  [new RegExp(GRAPH_APP_ID, 'i'), "Microsoft Graph's app id"],
];

/**
 * Check a set of templates. `files` maps a file name under infra/ to its
 * source. Returns a list of violations, each `<file>: <message>`; empty means
 * the check passes.
 */
function checkTemplates(files) {
  const problems = [];
  const fail = (file, msg) => problems.push(`${file}: ${msg}`);
  const names = Object.keys(files).filter((f) => f.endsWith('.bicep')).sort();

  if (!names.includes(SYNC_MODULE)) {
    fail(SYNC_MODULE, 'missing; the check has nothing to hold the identity to');
    return problems;
  }

  for (const file of names) {
    const src = files[file];
    const { code, found } = declarations(src);
    const isSync = file === SYNC_MODULE;

    // 3. Graph application permissions. Source text, so a pattern inside a
    // string (an app id, an extension reference) is caught too; comments are
    // not code and are skipped.
    const noComments = stripComments(src);
    for (const [re, what] of GRAPH_PATTERNS) {
      if (!re.test(noComments)) continue;
      if (!isSync) {
        fail(file, `grants or declares a Graph application permission (${what}); only the sync copy's identity may hold one`);
      }
    }
    for (const d of found) {
      if (d.type === 'Microsoft.Resources/deploymentScripts') {
        fail(file, `line ${d.line}: deployment script '${d.symbol}'; one could grant a Graph permission outside the template`);
      }
      if (isSync && d.type && /^Microsoft\.Graph\//.test(d.type)) {
        const principal = (d.src.match(/\bprincipalId:\s*([^\n]+)/) || [])[1];
        if (!principal || principal.trim() !== `${SYNC_IDENTITY_SYMBOL}.properties.principalId`) {
          fail(file, `line ${d.line}: Graph resource '${d.symbol}' is not granted to ${SYNC_IDENTITY_SYMBOL}`);
        }
      }
    }

    const identities = found.filter((d) => d.type === 'Microsoft.ManagedIdentity/userAssignedIdentities');
    const apps = found.filter((d) => d.type === 'Microsoft.App/containerApps');

    if (isSync) {
      // 1 and 4, on the module itself.
      const own = identities.filter((d) => d.symbol === SYNC_IDENTITY_SYMBOL && !d.existing);
      if (own.length !== 1) fail(file, `must declare exactly one identity '${SYNC_IDENTITY_SYMBOL}'`);
      if (identities.length !== own.length) fail(file, 'declares or references an identity other than its own');
      if (apps.length !== 1) {
        fail(file, `must declare exactly one Container App, found ${apps.length}`);
        continue;
      }
      const app = apps[0];
      if (/\bingress\s*:/.test(app.code)) fail(file, 'the sync app has an ingress; it must have no address');
      if (/\bsecrets\s*:|\bsecretRef\s*:|\bkeyVaultUrl\s*:/.test(app.code)) fail(file, 'the sync app carries secrets; it needs none');
      if (!/name:\s*'MCP_RUN_MODE',\s*value:\s*'sync'/.test(app.src)) fail(file, "the sync app does not set MCP_RUN_MODE to 'sync'");
      if (!/name:\s*'AzureWebJobsDisableHomepage',\s*value:\s*'true'/.test(app.src)) fail(file, "the sync app does not turn off the host's landing page");
      const id = identityBlock(app);
      if (!id) {
        fail(file, 'the sync app has no identity block');
        continue;
      }
      if (identityType(id) !== 'UserAssigned') fail(file, `the sync app's identity type is '${identityType(id)}', expected 'UserAssigned'`);
      for (const k of userIdentityKeys(id)) {
        if (!SYNC_USER_IDENTITIES.includes(k)) fail(file, `the sync app carries identity '${k}'`);
      }
      continue;
    }

    // 1. Nobody else declares, references or reads back the sync identity.
    for (const d of identities) {
      if (/name:\s*'[^'\n]*-sync'/.test(d.src) || d.symbol === SYNC_IDENTITY_SYMBOL) {
        fail(file, `line ${d.line}: declares or references the sync identity ('${d.symbol}'); it belongs to ${SYNC_MODULE} alone`);
      }
    }
    const syncModules = found.filter((d) => d.kind === 'module' && d.path === SYNC_MODULE);
    for (const out of SYNC_IDENTITY_OUTPUTS) {
      if (new RegExp(`\\.outputs\\.${out}\\b`).test(code) || new RegExp(`\\.outputs\\[\\s*'${out}'`).test(src)) {
        fail(file, `reads the sync identity back from the module (${out})`);
      }
    }

    // 5. Off by default.
    for (const mod of syncModules) {
      if (mod.condition !== 'syncCopy') fail(file, `line ${mod.line}: the sync copy is deployed without 'if (syncCopy)'`);
      if (!/^param syncCopy bool = false$/m.test(src)) fail(file, "deploys the sync copy but 'param syncCopy bool = false' is missing");
    }

    // 2. The answering app keeps its own identities and no others.
    for (const app of apps) {
      if (app.existing) continue;
      const id = identityBlock(app);
      if (id) {
        const type = identityType(id);
        if (!ANSWERING_IDENTITY_TYPES.includes(type)) fail(file, `line ${app.line}: Container App '${app.symbol}' identity type '${type}'`);
        for (const k of userIdentityKeys(id)) {
          if (!ANSWERING_USER_IDENTITIES.includes(k)) {
            fail(file, `line ${app.line}: Container App '${app.symbol}' carries identity '${k}'; the answering app may carry only ${ANSWERING_USER_IDENTITIES.join(' and ')}`);
          }
        }
      }
      for (const ref of identityRefs(app)) {
        if (!ANSWERING_IDENTITY_REFS.includes(ref)) {
          fail(file, `line ${app.line}: Container App '${app.symbol}' uses identity '${ref}'`);
        }
      }
      if (/\bsyncIdentity\b/.test(app.code)) {
        fail(file, `line ${app.line}: Container App '${app.symbol}' refers to the sync identity`);
      }
    }
  }
  return problems;
}

/** Source with comments blanked and strings intact, so a pattern inside a string still matches. */
function stripComments(src) {
  let out = '';
  let i = 0;
  let inString = false;
  let interpolation = 0;
  while (i < src.length) {
    const c = src[i];
    const code = !inString || interpolation > 0;
    if (code && c === '/' && src[i + 1] === '/') {
      while (i < src.length && src[i] !== '\n') {
        out += ' ';
        i += 1;
      }
      continue;
    }
    if (code && c === '/' && src[i + 1] === '*') {
      const end = src.indexOf('*/', i + 2);
      const stop = end === -1 ? src.length : end + 2;
      out += src.slice(i, stop).replace(/[^\n]/g, ' ');
      i = stop;
      continue;
    }
    if (c === "'" && interpolation === 0) inString = !inString;
    else if (inString && interpolation === 0 && c === '\\') {
      out += src.slice(i, i + 2);
      i += 2;
      continue;
    } else if (inString && c === '$' && src[i + 1] === '{') interpolation += 1;
    else if (interpolation > 0 && c === '}') interpolation -= 1;
    out += c;
    i += 1;
  }
  return out;
}

function readInfra(dir) {
  const files = {};
  for (const f of fs.readdirSync(dir)) {
    if (f.endsWith('.bicep')) files[f] = fs.readFileSync(path.join(dir, f), 'utf8');
  }
  return files;
}

if (require.main === module) {
  const dir = path.join(__dirname, '..', 'infra');
  const problems = checkTemplates(readInfra(dir));
  if (problems.length) {
    for (const p of problems) console.error(`::error::infra/${p}`);
    console.error(`sync identity check: ${problems.length} problem(s)`);
    process.exit(1);
  }
  console.log('sync identity check: the answering app carries no sync identity and no Graph application permission');
}

module.exports = { checkTemplates, readInfra, lex };
