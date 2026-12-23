#!/usr/bin/env node
/**
 * Access test mutations: prove the two-person access test for search_by_meaning
 * (src/__tests__/searchByMeaningAccess.test.ts) catches what it exists to catch.
 *
 * It runs that test file, and the tag wall test
 * (src/__tests__/searchByMeaningTags.test.ts), against the tree as it is,
 * which must pass, and then against broken copies of the server, each of
 * which must fail the test it names:
 *
 *   live-read-removed     every hit is returned as found, with no live read
 *   wrong-sign-in         the Graph client of the first person to ask is kept
 *                         and used for everyone after them (search_by_meaning
 *                         and eval_search build it in one place, so this
 *                         covers both)
 *   refused-item-counted  `count` includes the hits the live read refused
 *   tag-list-shared       the first person's read of the tag list is kept and
 *                         used for everyone after them (tag wall test)
 *   tag-list-ungated      the tag list is read whatever the agent key's
 *                         services and sites allow (tag wall test)
 *
 * Each copy is made in a temporary directory (src/, scripts/ and the config,
 * with node_modules linked), so the working tree is never changed. A broken
 * copy that fails to compile proves nothing, so a mutant only counts as caught
 * when Jest ran the tests and at least one of them failed. An anchor that is
 * missing or appears more than once fails the check, so a refactor that moves
 * the code also has to move the mutation.
 *
 *   npm run check:access-mutations      # node dev/access-test-mutations.js
 *
 * Exit 0 when the tree passes and every mutant is caught; 1 otherwise.
 */
'use strict';

const { spawnSync } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const TEST = 'src/__tests__/searchByMeaningAccess.test.ts';
const TAG_TEST = 'src/__tests__/searchByMeaningTags.test.ts';

/** Each mutant: a name, what it breaks, the test that must catch it (the access test unless named), and exact text replacements, each anchor appearing once. */
const MUTANTS = [
  {
    name: 'live-read-removed',
    what: 'the live read is removed: every hit is returned as found',
    edits: [
      {
        file: 'src/services/meaningSearch.ts',
        find: '      outcome = await reader.read(m.target);',
        replace: [
          '      outcome = {',
          '        ok: true as const,',
          "        item: (m.target.type === 'message'",
          "          ? { type: 'message' as const, messageId: m.target.messageId, subject: '', from: null, receivedDateTime: '', webLink: null, conversationId: null, chunks: null }",
          "          : { ...m.target, type: 'file' as const, name: '', lastModifiedDateTime: '', author: null, webUrl: null, chunks: null }) as LiveItem,",
          '      };',
        ].join('\n'),
      },
    ],
  },
  {
    name: 'wrong-sign-in',
    what: "the wrong person's sign-in: one Graph client is kept and reused for every caller",
    edits: [
      {
        file: 'src/functions/mcp/mcpEndpoint.ts',
        find: 'async function meaningContext(',
        replace: 'let meaningGraph: ReturnType<typeof createGraphClient> | undefined;\nasync function meaningContext(',
      },
      {
        file: 'src/functions/mcp/mcpEndpoint.ts',
        find: '    graph: createGraphClient(token),',
        replace: '    graph: (meaningGraph ??= createGraphClient(token)),',
      },
    ],
  },
  {
    name: 'refused-item-counted',
    what: 'a refused item is counted: `count` includes hits the live read refused',
    edits: [
      {
        file: 'src/services/meaningSearch.ts',
        find: '  const readOne = async (m: Merged): Promise<void> => {',
        replace: '  let refusedCount = 0;\n  const readOne = async (m: Merged): Promise<void> => {',
      },
      {
        file: 'src/services/meaningSearch.ts',
        find: '    const rule = liveReadRule(outcome.code);',
        replace: '    refusedCount++;\n    const rule = liveReadRule(outcome.code);',
      },
      {
        file: 'src/services/meaningSearch.ts',
        find: '    count: results.length,',
        replace: '    count: results.length + refusedCount,',
      },
    ],
  },
  {
    name: 'tag-list-shared',
    what: "one person's tag list is used for everyone: the first read is kept and reused",
    test: TAG_TEST,
    edits: [
      {
        file: 'src/services/meaningSearch.ts',
        find: 'const siteOpens = new Map',
        replace: 'let sharedTagList: ReturnType<typeof readTagList> | undefined;\nconst siteOpens = new Map',
      },
      {
        file: 'src/services/meaningSearch.ts',
        find: "? readTagList(ctx.graph, ctx.tags.location, 'caller', AbortSignal.timeout(CALLER_READ_TIMEOUT_MS))",
        replace: "? (sharedTagList ??= readTagList(ctx.graph, ctx.tags.location, 'caller', AbortSignal.timeout(CALLER_READ_TIMEOUT_MS)))",
      },
    ],
  },
  {
    name: 'tag-list-ungated',
    what: "the tag list is read whatever the agent key's services and sites allow",
    test: TAG_TEST,
    edits: [
      {
        file: 'src/services/meaningSearch.ts',
        find: '  if (!ctx.sitesAllowed) return false;\n  if (!location) return true;\n  return allowedSites.length === 0 || allowedSites.some((s) => s.id === location.siteId);\n',
        replace: '  return ctx.sitesAllowed || location === null || allowedSites.length >= 0;\n',
      },
    ],
  },
];

function count(haystack, needle) {
  let n = 0;
  for (let i = haystack.indexOf(needle); i !== -1; i = haystack.indexOf(needle, i + needle.length)) n++;
  return n;
}

/** A copy of the tree Jest needs, in a fresh temporary directory. */
function copyTree() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'access-mutant-'));
  for (const entry of ['src', 'scripts']) fs.cpSync(path.join(ROOT, entry), path.join(dir, entry), { recursive: true });
  for (const file of fs.readdirSync(ROOT).filter((f) => f === 'package.json' || /^tsconfig.*\.json$/.test(f))) {
    fs.copyFileSync(path.join(ROOT, file), path.join(dir, file));
  }
  fs.symlinkSync(path.join(ROOT, 'node_modules'), path.join(dir, 'node_modules'), 'dir');
  return dir;
}

function applyEdits(dir, edits) {
  for (const e of edits) {
    const file = path.join(dir, e.file);
    const text = fs.readFileSync(file, 'utf8');
    const n = count(text, e.find);
    if (n !== 1) throw new Error(`${e.file}: the anchor appears ${n} times, not once: ${JSON.stringify(e.find)}`);
    fs.writeFileSync(file, text.replace(e.find, () => e.replace));
  }
}

/** Run one test file in `dir`. Returns what Jest reported. */
function runTest(dir, test) {
  const out = path.join(dir, 'jest-result.json');
  const res = spawnSync(process.execPath, [path.join(ROOT, 'node_modules', 'jest', 'bin', 'jest.js'), '--ci', '--json', `--outputFile=${out}`, test], {
    cwd: dir,
    encoding: 'utf8',
    timeout: 300_000,
  });
  let report = null;
  try {
    report = JSON.parse(fs.readFileSync(out, 'utf8'));
  } catch {
    report = null;
  }
  const failed = report
    ? report.testResults.flatMap((r) => r.assertionResults.filter((a) => a.status === 'failed').map((a) => a.fullName))
    : [];
  const ranTests = report ? report.numTotalTests > 0 && report.numRuntimeErrorTestSuites === 0 : false;
  return { exit: res.status, ranTests, passed: report ? report.numPassedTests : 0, failed, stderr: res.stderr ?? '' };
}

function main() {
  const results = [];
  let ok = true;

  const baseDir = copyTree();
  try {
    for (const test of [TEST, TAG_TEST]) {
      const base = runTest(baseDir, test);
      const clean = base.exit === 0 && base.ranTests && base.failed.length === 0;
      results.push(`${clean ? 'PASS' : 'FAIL'}  unchanged tree, ${path.basename(test)}: ${clean ? `${base.passed} tests pass` : 'does not pass as it is'}`);
      if (!clean) {
        ok = false;
        process.stderr.write(base.stderr.slice(-4000));
      }
    }
  } finally {
    fs.rmSync(baseDir, { recursive: true, force: true });
  }

  for (const m of MUTANTS) {
    const dir = copyTree();
    try {
      applyEdits(dir, m.edits);
      const r = runTest(dir, m.test ?? TEST);
      const caught = r.ranTests && r.failed.length > 0;
      if (!caught) ok = false;
      const detail = caught
        ? `caught by ${r.failed.length} test(s), e.g. "${r.failed[0]}"`
        : r.ranTests ? 'NOT CAUGHT: every test passed' : 'NOT PROVEN: the mutant did not compile or the suite did not run';
      results.push(`${caught ? 'PASS' : 'FAIL'}  ${m.name}: ${m.what}. ${detail}`);
      if (!r.ranTests) process.stderr.write(r.stderr.slice(-4000));
    } catch (err) {
      ok = false;
      results.push(`FAIL  ${m.name}: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }

  console.log(results.join('\n'));
  return ok ? 0 : 1;
}

if (require.main === module) process.exit(main());

module.exports = { MUTANTS, count };
