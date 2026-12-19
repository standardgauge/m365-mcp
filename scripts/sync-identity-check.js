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
 *   2. Every other Container App in infra/ (the answering app) carries exactly
 *      the identities it carried before, no more and no fewer: the image-pull
 *      identity, the runtime identity and its system-assigned identity. Every
 *      `identity:` it names, on a registry or a Key Vault reference, is one of
 *      those. Matching the symbol text is not enough, since a symbol is only a
 *      name for a declaration, so each symbol must resolve, in the same file,
 *      to one unconditional user-assigned identity declared there (not
 *      `existing`, not in a loop) whose name is exactly the literal it has
 *      today. Those names and the sync identity's end in different suffixes,
 *      so no value of appName makes one equal another (see `distinct`).
 *   3. No template other than the sync module grants or declares a Graph
 *      application permission: no Microsoft Graph Bicep resource, app role
 *      assignment, required resource access or Graph app id, and no deployment
 *      script anywhere, since one could grant a permission out of sight. In the
 *      sync module a Graph resource is allowed only if its principal is the
 *      sync identity.
 *   4. The sync app itself has no ingress, no secrets, MCP_RUN_MODE=sync, the
 *      host's landing page off, no setting named for either session store key
 *      (MCP_SESSION_HMAC_KEY, MCP_DATA_ENCRYPTION_KEY: the sync copy reads mail
 *      through index grants and must never be able to decrypt a person's
 *      session), and exactly the image-pull identity and its
 *      own. Its own resolves the same way: one unconditional declaration named
 *      exactly '${appName}-sync'. The image-pull identity is a parameter, so
 *      every template deploying the module must pass it the resolved
 *      acrPullIdentity and nothing else.
 *   5. The templates that deploy it do so only behind `syncCopy`, which
 *      defaults to false.
 *   6. Every rule above holds in every template the deployment can reach, so
 *      the set of files checked is closed: every .bicep file under infra/, at
 *      any depth, is checked, and a template may deploy nothing the check
 *      cannot read. Each `module` must name a local .bicep file inside infra/,
 *      which is then one of the checked files; a registry (br:) or template
 *      spec (ts:) module, an ARM JSON module, a path outside infra/ or a file
 *      that is not there fails. So does any Microsoft.Resources resource (a
 *      nested deployment, template spec, deployment stack or deployment
 *      script), any `import ... from` a file outside the checked set, and any
 *      Bicep extension or provider outside the sync module, since each of
 *      those deploys or reaches something whose source is not here. Point 3
 *      then covers a nested module the same as a root template: a grant
 *      passed down a module chain is still a grant in a checked file.
 *
 * Those rules read Bicep source, with comments and string contents taken into
 * account. A source reader has to be right about every way Bicep can spell
 * the same deployment, and three review rounds each found one it missed (a
 * symbol renamed by a condition, a grant in a nested module, a resource type
 * in lower case). So the same property is also checked on what the templates
 * evaluate to, where Bicep itself has resolved every name, module, condition
 * and expression:
 *
 *   7. infra/snapshots/ holds each entry template evaluated offline by
 *      `bicep snapshot` with every option at its default and with syncCopy on
 *      (scripts/bicep-snapshots.sh; CI's Template Snapshots job fails when a
 *      template no longer evaluates to its snapshot). For each template, the
 *      sync-copy snapshot must be the default one plus exactly two resources,
 *      the sync app and its own identity, with every default resource
 *      unchanged. The sync identity's resource id, read from what the sync
 *      app carries, appears in no other resource at all, so nothing else holds
 *      it, is granted to it or reads it. No snapshot holds a Microsoft Graph or
 *      Microsoft.Resources resource or an app role assignment. Types, keys and
 *      ids are compared without regard to case, as Azure compares them.
 *
 * Both halves are functions over file contents, so
 * src/__tests__/syncIdentityCheck.test.ts can run them against deliberately
 * broken copies of the templates and snapshots as well as the real ones. The
 * check itself needs no Bicep CLI; the snapshots are committed.
 *
 *   node scripts/sync-identity-check.js   # every .bicep file under infra/, and infra/snapshots/
 */
'use strict';

const fs = require('fs');
const path = require('path');

const SYNC_MODULE = 'sync-copy.bicep';
const SYNC_IDENTITY_SYMBOL = 'syncIdentity';
const SYNC_IDENTITY_OUTPUTS = ['identityPrincipalId', 'identityClientId'];

// What the answering app carries: exactly these, as declared today.
const ANSWERING_IDENTITY_TYPE = 'SystemAssigned, UserAssigned';
const ANSWERING_USER_IDENTITIES = ['${acrPullIdentity.id}', '${runtimeIdentity.id}'];
const ANSWERING_IDENTITY_REFS = ['acrPullIdentity.id', 'runtimeIdentity.id', "'system'"];

// What each identity symbol must resolve to: the exact `name:` of the one
// user-assigned identity it declares. The answering symbols are checked in
// every template with an answering app or a sync module; the sync symbol in
// the sync module.
const ANSWERING_IDENTITY_NAMES = {
  acrPullIdentity: "'${appName}-acr-pull'",
  runtimeIdentity: "'${appName}-runtime'",
};
const SYNC_IDENTITY_NAME = "'${appName}-sync'";

// What the sync app carries: exactly these.
const SYNC_IDENTITY_TYPE = 'UserAssigned';
const SYNC_USER_IDENTITIES = ['${acrPullIdentityId}', '${syncIdentity.id}'];
/** Session store keys. The sync copy must never be given either (docs/index-grants.md). */
const SESSION_KEYS = ['MCP_SESSION_HMAC_KEY', 'MCP_DATA_ENCRYPTION_KEY'];
const SYNC_IDENTITY_REFS = ['acrPullIdentityId'];
// The module parameter that names the sync app's image-pull identity, and the
// only value a deploying template may pass it.
const SYNC_PULL_PARAM = 'acrPullIdentityId';
const SYNC_PULL_VALUE = 'acrPullIdentity.id';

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
      loop: /\[\s*for\b/.test(head),
      condition: (head.match(/=\s*if\s*\((.*)\)/) || [])[1] || null,
      code: code.slice(start, end),
      src: src.slice(start, end),
      line: src.slice(0, m.index + m[0].indexOf(m[1])).split('\n').length,
    });
  }
  return { code, found };
}

/**
 * Whether a declaration is a resource of `type`. Azure resource types are
 * case-insensitive, and Bicep compiles `microsoft.app/containerapps` as
 * readily as `Microsoft.App/containerApps`, so every type comparison here goes
 * through this rather than `===`.
 */
function isType(decl, type) {
  return typeof decl.type === 'string' && decl.type.toLowerCase() === type.toLowerCase();
}

/** The `identity: { ... }` object at the top level of a resource body, as source. */
function identityBlock(decl) {
  const at = decl.code.search(/\n\s*identity\s*:\s*\{/i);
  if (at === -1) return null;
  const open = decl.code.indexOf('{', at);
  const { start, end } = block(decl.code, open);
  return { code: decl.code.slice(start, end), src: decl.src.slice(start, end) };
}

/** Keys of identity.userAssignedIdentities, as written in source. */
function userIdentityKeys(identity) {
  const at = identity.code.search(/\buserAssignedIdentities\s*:\s*\{/i);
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
  return [...decl.code.matchAll(/\bidentity\s*:\s*([^\s{][^\n]*)/gi)].map((m) => {
    const expr = m[1].trimEnd();
    const off = m.index + m[0].indexOf(expr);
    return decl.src.slice(off, off + expr.length);
  });
}

/**
 * The properties at the top level of the object whose `{` is at `open` in the
 * lexed code, as a map from key to its value in source, trimmed, with any
 * trailing comment dropped. A value that opens a block is its first line only.
 * Lexed code and source line up character for character, so offsets found in
 * one apply to the other.
 */
function topProps(code, src, open) {
  const { end } = block(code, open);
  const props = new Map();
  let depth = 0;
  for (let j = open + 1; j < end - 1; j += 1) {
    const c = code[j];
    if (c === '{' || c === '[' || c === '(') depth += 1;
    else if (c === '}' || c === ']' || c === ')') depth -= 1;
    else if (c === '\n' && depth === 0) {
      const m = code.slice(j + 1, end - 1).match(/^[ \t]*(\w+)[ \t]*:[ \t]*/);
      if (!m) continue;
      const from = j + 1 + m[0].length;
      let to = code.indexOf('\n', from);
      if (to === -1 || to > end - 1) to = end - 1;
      while (to > from && /\s/.test(code[to - 1])) to -= 1;
      const value = src.slice(from, to);
      // A repeated key is ambiguous; keep every value so a check can refuse it.
      // Keys are case-insensitive in ARM, so `Name:` is `name:`.
      const key = m[1].toLowerCase();
      props.set(key, props.has(key) ? [...[].concat(props.get(key)), value] : value);
    }
  }
  return props;
}

/** Top-level properties of a declaration's body. */
function declProps(decl) {
  return topProps(decl.code, decl.src, 0);
}

/**
 * Whether two names `'${<anything>}<a>'` and `'${<anything>}<b>'` can never be
 * equal, whatever the interpolated prefixes are: true when neither suffix ends
 * with the other. This is what proves an answering identity is never the sync
 * identity, rather than trusting that their symbols differ.
 */
function distinct(a, b) {
  const suffix = (name) => {
    const m = name.match(/^'\$\{\w+\}([^'$]+)'$/);
    return m ? m[1] : null;
  };
  const x = suffix(a);
  const y = suffix(b);
  return x !== null && y !== null && !x.endsWith(y) && !y.endsWith(x);
}

/**
 * Prove `symbol` in this file resolves to exactly one unconditional
 * user-assigned identity declared here, named exactly `name`. Returns the
 * problems, each without the file prefix.
 */
function resolveIdentity(found, symbol, name) {
  const decls = found.filter((d) => d.symbol === symbol);
  if (decls.length !== 1) return [`'${symbol}' must be declared exactly once in this file, found ${decls.length}`];
  const d = decls[0];
  const at = `line ${d.line}: '${symbol}'`;
  const problems = [];
  if (!isType(d, 'Microsoft.ManagedIdentity/userAssignedIdentities')) {
    problems.push(`${at} must be a Microsoft.ManagedIdentity/userAssignedIdentities resource, is ${d.type || `a ${d.kind}`}`);
    return problems;
  }
  if (d.existing) problems.push(`${at} is an 'existing' reference; it must be declared here so what it names is known`);
  if (d.condition !== null) problems.push(`${at} is conditional (if (${d.condition})); it must be declared unconditionally`);
  if (d.loop) problems.push(`${at} is declared in a loop; it must be one identity`);
  const props = declProps(d);
  const actual = props.get('name');
  if (actual !== name) {
    problems.push(`${at} is named ${Array.isArray(actual) ? actual.join(' and ') : actual || 'nothing'}, expected exactly ${name}; only the exact names prove the answering and sync identities apart`);
  }
  if (props.has('scope')) problems.push(`${at} sets a scope; it must be declared in the deployment's own resource group`);
  return problems;
}

/** Problems with a list of identity keys that is not exactly `expected`, as a multiset. */
function exactKeys(keys, expected, who) {
  const problems = [];
  for (const k of new Set(keys)) {
    if (!expected.includes(k)) problems.push(`${who} carries identity '${k}'; it may carry only ${expected.join(' and ')}`);
  }
  for (const k of expected) {
    const count = keys.filter((x) => x === k).length;
    if (count === 0) problems.push(`${who} does not carry identity '${k}'; it must carry exactly ${expected.join(' and ')}`);
    if (count > 1) problems.push(`${who} lists identity '${k}' ${count} times`);
  }
  return problems;
}

function identityType(identity) {
  const m = identity.src.match(/\btype\s*:\s*'([^']*)'/i);
  return m ? m[1] : null;
}

const GRAPH_PATTERNS = [
  [/\bMicrosoft\.Graph\//i, 'a Microsoft Graph Bicep resource'],
  [/\b(extension|provider|import)\s+(microsoftGraph\w*|'(br:mcr\.microsoft\.com\/bicep\/extensions\/)?microsoftgraph)/i, 'the Microsoft Graph Bicep extension'],
  [/appRoleAssign/i, 'an app role assignment'],
  [/\brequiredResourceAccess\b/i, 'required resource access on an app registration'],
  [new RegExp(GRAPH_APP_ID, 'i'), "Microsoft Graph's app id"],
];

/**
 * Where a local module or import path declared in `file` points, as a path
 * relative to infra/, or null when it is not a local path inside infra/.
 */
function resolveLocal(file, target) {
  if (/^(br|ts)[:/]/i.test(target) || /^[a-z][a-z0-9+.-]*:/i.test(target) || target.startsWith('/') || target.includes('\\')) return null;
  const resolved = path.posix.normalize(path.posix.join(path.posix.dirname(file), target));
  if (resolved === '..' || resolved.startsWith('../') || resolved.startsWith('/')) return null;
  return resolved;
}

/**
 * Point 6: problems with anything in `file` that deploys or pulls in source
 * the check does not read. `names` is the set of checked files.
 */
function closedGraph(file, src, code, found, names) {
  const problems = [];
  for (const d of found) {
    if (d.kind === 'module') {
      const resolved = resolveLocal(file, d.path);
      if (resolved === null) {
        problems.push(`line ${d.line}: module '${d.symbol}' comes from '${d.path}', which is not a local file under infra/; the check can only vouch for templates it reads`);
      } else if (!resolved.endsWith('.bicep')) {
        problems.push(`line ${d.line}: module '${d.symbol}' is '${d.path}', not a Bicep file; the check can only vouch for templates it reads`);
      } else if (!names.includes(resolved)) {
        problems.push(`line ${d.line}: module '${d.symbol}' is '${d.path}', which is not among the checked templates`);
      }
    }
    if (d.type && /^Microsoft\.Resources\//i.test(d.type)) {
      problems.push(
        /^Microsoft\.Resources\/deploymentScripts$/i.test(d.type)
          ? `line ${d.line}: deployment script '${d.symbol}'; one could grant a Graph permission outside the template`
          : `line ${d.line}: ${d.type} resource '${d.symbol}'; it deploys a template the check does not read`,
      );
    }
  }
  // Statements the declaration scan does not see. Lexed code and source line
  // up, so the quoted text is read from the source at the same offset.
  const re = /^[ \t]*(import|extension|provider)\b(?![ \t]*:)([^\n]*)/gm;
  let m;
  while ((m = re.exec(code)) !== null) {
    const line = src.slice(0, m.index).split('\n').length;
    const stmt = src.slice(m.index, m.index + m[0].length).trim();
    if (m[1] === 'import') {
      const from = stmt.match(/\bfrom\s+'([^']*)'/);
      if (from) {
        const resolved = resolveLocal(file, from[1]);
        if (resolved === null || !names.includes(resolved)) {
          problems.push(`line ${line}: imports from '${from[1]}', which is not among the checked templates`);
        }
        continue;
      }
    }
    if (file === SYNC_MODULE) continue;
    if (/microsoftgraph/i.test(stmt)) continue; // point 3 reports it
    problems.push(`line ${line}: '${stmt}'; a Bicep extension reaches an API outside Azure Resource Manager, and only the sync module may use one`);
  }
  return problems;
}

/**
 * Check a set of templates. `files` maps a path under infra/ (forward
 * slashes, e.g. `main.bicep` or `modules/x.bicep`) to its source. Returns a list of violations, each `<file>: <message>`; empty means
 * the check passes.
 */
function checkTemplates(files) {
  const problems = [];
  const fail = (file, msg) => problems.push(`${file}: ${msg}`);
  const names = Object.keys(files).filter((f) => f.endsWith('.bicep')).sort();

  // The names are what keeps the identities apart, so prove it on the
  // constants too: an edit that made two of them collide fails here.
  const allNames = [...Object.values(ANSWERING_IDENTITY_NAMES), SYNC_IDENTITY_NAME];
  for (let a = 0; a < allNames.length; a += 1) {
    for (let b = a + 1; b < allNames.length; b += 1) {
      if (!distinct(allNames[a], allNames[b])) fail('sync-identity-check.js', `identity names ${allNames[a]} and ${allNames[b]} can resolve to the same identity`);
    }
  }

  if (!names.includes(SYNC_MODULE)) {
    fail(SYNC_MODULE, 'missing; the check has nothing to hold the identity to');
    return problems;
  }

  for (const file of names) {
    const src = files[file];
    const { code, found } = declarations(src);
    const isSync = file === SYNC_MODULE;

    // 6. Nothing deployed from here escapes the checked set.
    for (const p of closedGraph(file, src, code, found, names)) fail(file, p);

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
      if (isSync && d.type && /^Microsoft\.Graph\//i.test(d.type)) {
        const principal = (d.src.match(/\bprincipalId\s*:\s*([^\n]+)/i) || [])[1];
        if (!principal || principal.trim() !== `${SYNC_IDENTITY_SYMBOL}.properties.principalId`) {
          fail(file, `line ${d.line}: Graph resource '${d.symbol}' is not granted to ${SYNC_IDENTITY_SYMBOL}`);
        }
      }
    }

    const identities = found.filter((d) => isType(d, 'Microsoft.ManagedIdentity/userAssignedIdentities'));
    const apps = found.filter((d) => isType(d, 'Microsoft.App/containerApps'));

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
      if (/\bingress\s*:/i.test(app.code)) fail(file, 'the sync app has an ingress; it must have no address');
      if (/\bsecrets\s*:|\bsecretRef\s*:|\bkeyVaultUrl\s*:/i.test(app.code)) fail(file, 'the sync app carries secrets; it needs none');
      if (!/name:\s*'MCP_RUN_MODE',\s*value:\s*'sync'/.test(app.src)) fail(file, "the sync app does not set MCP_RUN_MODE to 'sync'");
      if (!/name:\s*'AzureWebJobsDisableHomepage',\s*value:\s*'true'/.test(app.src)) fail(file, "the sync app does not turn off the host's landing page");
      for (const key of SESSION_KEYS) {
        if (new RegExp(`\\b${key}\\b`).test(app.src)) fail(file, `the sync app names ${key}; it must hold no session store key`);
      }
      const id = identityBlock(app);
      if (!id) {
        fail(file, 'the sync app has no identity block');
        continue;
      }
      if (identityType(id) !== SYNC_IDENTITY_TYPE) fail(file, `the sync app's identity type is '${identityType(id)}', expected '${SYNC_IDENTITY_TYPE}'`);
      for (const p of exactKeys(userIdentityKeys(id), SYNC_USER_IDENTITIES, 'the sync app')) fail(file, p);
      for (const ref of identityRefs(app)) {
        if (!SYNC_IDENTITY_REFS.includes(ref)) fail(file, `the sync app uses identity '${ref}'`);
      }
      for (const p of resolveIdentity(found, SYNC_IDENTITY_SYMBOL, SYNC_IDENTITY_NAME)) fail(file, p);
      continue;
    }

    // 1. Nobody else declares, references or reads back the sync identity.
    for (const d of identities) {
      if (/name:\s*'[^'\n]*-sync'/.test(d.src) || d.symbol === SYNC_IDENTITY_SYMBOL) {
        fail(file, `line ${d.line}: declares or references the sync identity ('${d.symbol}'); it belongs to ${SYNC_MODULE} alone`);
      }
    }
    const syncModules = found.filter((d) => d.kind === 'module' && resolveLocal(file, d.path) === SYNC_MODULE);
    for (const out of SYNC_IDENTITY_OUTPUTS) {
      if (new RegExp(`\\.outputs\\.${out}\\b`).test(code) || new RegExp(`\\.outputs\\[\\s*'${out}'`).test(src)) {
        fail(file, `reads the sync identity back from the module (${out})`);
      }
    }

    // 5. Off by default. And 4: the sync app's image-pull identity is the
    // resolved acrPullIdentity, not whatever a caller passes.
    for (const mod of syncModules) {
      if (mod.condition !== 'syncCopy') fail(file, `line ${mod.line}: the sync copy is deployed without 'if (syncCopy)'`);
      if (!/^param syncCopy bool = false$/m.test(src)) fail(file, "deploys the sync copy but 'param syncCopy bool = false' is missing");
      const at = mod.code.search(/\n\s*params\s*:\s*\{/i);
      const passed = at === -1 ? undefined : topProps(mod.code, mod.src, mod.code.indexOf('{', at)).get(SYNC_PULL_PARAM.toLowerCase());
      if (passed !== SYNC_PULL_VALUE) {
        fail(file, `line ${mod.line}: the sync copy is passed ${SYNC_PULL_PARAM}: ${passed || '(nothing)'}, expected exactly ${SYNC_PULL_VALUE}`);
      }
    }

    // 2. The answering app keeps exactly its own identities, and each symbol
    // it names resolves to the identity it names today.
    const answeringApps = apps.filter((app) => !app.existing);
    if (answeringApps.length || syncModules.length) {
      for (const [symbol, name] of Object.entries(ANSWERING_IDENTITY_NAMES)) {
        for (const p of resolveIdentity(found, symbol, name)) fail(file, p);
      }
    }
    for (const app of answeringApps) {
      const who = `line ${app.line}: Container App '${app.symbol}'`;
      const id = identityBlock(app);
      if (!id) {
        fail(file, `${who} has no identity block; it must carry exactly ${ANSWERING_USER_IDENTITIES.join(' and ')}`);
      } else {
        const type = identityType(id);
        if (type !== ANSWERING_IDENTITY_TYPE) fail(file, `${who} identity type '${type}', expected '${ANSWERING_IDENTITY_TYPE}'`);
        for (const p of exactKeys(userIdentityKeys(id), ANSWERING_USER_IDENTITIES, who)) fail(file, p);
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

/** Every .bicep file under `dir`, at any depth, keyed by its path relative to `dir`. */
function readInfra(dir) {
  const files = {};
  const walk = (rel) => {
    for (const entry of fs.readdirSync(path.join(dir, rel), { withFileTypes: true })) {
      const child = rel ? `${rel}/${entry.name}` : entry.name;
      if (entry.isDirectory()) walk(child);
      else if (entry.name.endsWith('.bicep')) files[child] = fs.readFileSync(path.join(dir, child), 'utf8');
    }
  };
  walk('');
  return files;
}

// ── Point 7: what the templates evaluate to ────────────────────────────────

// The entry templates whose sync-copy snapshot must equal the default one plus
// the sync app and its identity. Each needs both snapshots.
const SNAPSHOT_TEMPLATES = ['main', 'container-app'];
const CONTAINER_APP_TYPE = 'microsoft.app/containerapps';
const IDENTITY_TYPE = 'microsoft.managedidentity/userassignedidentities';
const FORBIDDEN_SNAPSHOT_TYPES = [
  [/^microsoft\.graph\//i, 'a Microsoft Graph resource'],
  [/approleassign/i, 'an app role assignment'],
  [/^microsoft\.resources\//i, 'a Microsoft.Resources resource (nested deployment, template spec, stack or script)'],
];

/** A value's own property `key`, matched without regard to case as ARM does. */
function prop(obj, key) {
  if (!obj || typeof obj !== 'object') return undefined;
  const k = Object.keys(obj).find((x) => x.toLowerCase() === key.toLowerCase());
  return k === undefined ? undefined : obj[k];
}

/** JSON with object keys sorted, so two resources compare by value alone. */
function canonical(value) {
  if (Array.isArray(value)) return `[${value.map(canonical).join(',')}]`;
  if (value && typeof value === 'object') {
    return `{${Object.keys(value)
      .sort()
      .map((k) => `${JSON.stringify(k)}:${canonical(value[k])}`)
      .join(',')}}`;
  }
  return JSON.stringify(value);
}

const lower = (x) => (typeof x === 'string' ? x.toLowerCase() : '');

/** Whether a Container App runs as the sync copy: MCP_RUN_MODE is exactly 'sync'. */
function isSyncApp(res) {
  const containers = prop(prop(prop(res, 'properties'), 'template'), 'containers') || [];
  return containers.some((c) => (prop(c, 'env') || []).some((e) => prop(e, 'name') === 'MCP_RUN_MODE' && prop(e, 'value') === 'sync'));
}

/**
 * Check the evaluated templates. `snapshots` maps a snapshot's base name
 * (`main.default`, `main.sync-copy`, ...) to its parsed JSON. Returns
 * violations, each `snapshots/<name>: <message>`.
 */
function checkSnapshots(snapshots) {
  const problems = [];
  const fail = (name, msg) => problems.push(`snapshots/${name}.snapshot.json: ${msg}`);
  const resourcesOf = (name) => {
    const list = prop(snapshots[name], 'predictedResources');
    return Array.isArray(list) ? list : null;
  };

  for (const name of Object.keys(snapshots).sort()) {
    const resources = resourcesOf(name);
    if (!resources) {
      fail(name, 'has no predictedResources list');
      continue;
    }
    const ids = new Set();
    for (const res of resources) {
      const type = prop(res, 'type');
      for (const [re, what] of FORBIDDEN_SNAPSHOT_TYPES) {
        if (re.test(type || '')) fail(name, `deploys ${what}: ${type} '${prop(res, 'name')}'`);
      }
      const id = lower(prop(res, 'id'));
      if (ids.has(id)) fail(name, `deploys '${prop(res, 'id')}' more than once`);
      ids.add(id);
    }
    const syncApps = resources.filter((r) => lower(prop(r, 'type')) === CONTAINER_APP_TYPE && isSyncApp(r));
    if (!name.endsWith('.sync-copy') && syncApps.length) {
      fail(name, `deploys a sync app ('${prop(syncApps[0], 'name')}') with syncCopy off`);
    }
  }

  for (const template of SNAPSHOT_TEMPLATES) {
    const base = `${template}.default`;
    const sync = `${template}.sync-copy`;
    const baseRes = resourcesOf(base);
    const syncRes = resourcesOf(sync);
    if (!baseRes || !syncRes) {
      for (const n of [base, sync]) if (!snapshots[n]) fail(n, 'missing; the evaluated check has nothing to compare');
      continue;
    }

    // The sync app, and the identity that is its own: everything it carries
    // except what it pulls images with.
    const syncApps = syncRes.filter((r) => lower(prop(r, 'type')) === CONTAINER_APP_TYPE && isSyncApp(r));
    if (syncApps.length !== 1) {
      fail(sync, `must deploy exactly one Container App with MCP_RUN_MODE=sync, found ${syncApps.length}`);
      continue;
    }
    const app = syncApps[0];
    const config = prop(prop(app, 'properties'), 'configuration');
    const identity = prop(app, 'identity');
    const carried = Object.keys(prop(identity, 'userAssignedIdentities') || {}).map(lower);
    const pull = (prop(config, 'registries') || []).map((r) => lower(prop(r, 'identity')));
    const own = carried.filter((id) => !pull.includes(id));
    if (lower(prop(identity, 'type')) !== 'userassigned') {
      fail(sync, `the sync app's identity type is '${prop(identity, 'type')}', expected 'UserAssigned'`);
    }
    if (own.length !== 1) {
      fail(sync, `the sync app must carry exactly one identity of its own besides its image-pull identity, carries ${own.length}`);
      continue;
    }
    const syncId = own[0];
    if (prop(config, 'ingress')) fail(sync, 'the sync app has an ingress; it must have no address');
    const secrets = prop(config, 'secrets');
    if (Array.isArray(secrets) ? secrets.length : secrets) fail(sync, 'the sync app carries secrets; it needs none');
    const homepage = (prop(prop(prop(app, 'properties'), 'template'), 'containers') || []).some((c) =>
      (prop(c, 'env') || []).some((e) => prop(e, 'name') === 'AzureWebJobsDisableHomepage' && prop(e, 'value') === 'true'),
    );
    if (!homepage) fail(sync, "the sync app does not turn off the host's landing page");
    for (const c of prop(prop(prop(app, 'properties'), 'template'), 'containers') || []) {
      for (const e of prop(c, 'env') || []) {
        const name = String(prop(e, 'name') ?? '');
        if (SESSION_KEYS.some((k) => k.toLowerCase() === name.toLowerCase())) fail(sync, `the sync app names ${name}; it must hold no session store key`);
      }
    }

    // Turning syncCopy on adds the sync app and its identity, and changes
    // nothing else: every default resource is there, unchanged.
    const key = (r) => `${lower(prop(r, 'type'))} ${lower(prop(r, 'id'))}`;
    const before = new Map(baseRes.map((r) => [key(r), canonical(r)]));
    const after = new Map(syncRes.map((r) => [key(r), r]));
    for (const [k, value] of before) {
      if (!after.has(k)) fail(sync, `drops '${k}', which the default deploys`);
      else if (canonical(after.get(k)) !== value) fail(sync, `changes '${k}' from what the default deploys`);
    }
    const expected = new Set([key(app), `${IDENTITY_TYPE} ${syncId}`]);
    for (const k of after.keys()) {
      if (!before.has(k) && !expected.has(k)) fail(sync, `adds '${k}'; the sync copy may add only its app and its own identity`);
    }
    for (const k of expected) {
      if (!after.has(k)) fail(sync, `does not deploy '${k}'`);
      else if (before.has(k)) fail(sync, `'${k}' is deployed with syncCopy off too`);
    }

    // The sync identity's id appears in no other resource: nothing else
    // carries it, is granted to it or reads it.
    for (const r of syncRes) {
      if (r === app || expected.has(key(r))) continue;
      if (canonical(r).toLowerCase().includes(syncId)) {
        fail(sync, `${prop(r, 'type')} '${prop(r, 'name')}' refers to the sync identity '${syncId}'`);
      }
    }
  }
  return problems;
}

/** Every infra/snapshots/*.snapshot.json, parsed, keyed by base name. */
function readSnapshots(dir) {
  const out = {};
  if (!fs.existsSync(dir)) return out;
  for (const f of fs.readdirSync(dir)) {
    if (f.endsWith('.snapshot.json')) out[f.slice(0, -'.snapshot.json'.length)] = JSON.parse(fs.readFileSync(path.join(dir, f), 'utf8'));
  }
  return out;
}

if (require.main === module) {
  const dir = path.join(__dirname, '..', 'infra');
  const problems = [...checkTemplates(readInfra(dir)), ...checkSnapshots(readSnapshots(path.join(dir, 'snapshots')))];
  if (problems.length) {
    for (const p of problems) console.error(`::error::infra/${p}`);
    console.error(`sync identity check: ${problems.length} problem(s)`);
    process.exit(1);
  }
  console.log('sync identity check: the answering app carries no sync identity and no Graph application permission');
}

module.exports = { checkTemplates, checkSnapshots, readInfra, readSnapshots, lex, distinct };
