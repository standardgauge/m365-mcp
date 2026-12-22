#!/usr/bin/env node
/**
 * access-check.js: run the two-person access cases for search_by_meaning
 * against a real deployment, before a firm relies on it.
 *
 * The build runs the same cases on every change against a fake Graph
 * (src/__tests__/searchByMeaningAccess.test.ts). This runs them against the
 * firm's own tenant, with two real people whose access differs, and content an
 * administrator set up for the purpose (docs/search-by-meaning-access-test.md).
 *
 *   ACCESS_CHECK_KEY_A=m365k_... ACCESS_CHECK_KEY_B=m365k_... \
 *     node scripts/access-check.js https://mcp.example.com plan.json
 *
 * Each key is an ordinary read-only agent key, minted by its own person. The
 * plan names the test items by a made-up marker word that appears in each
 * item's title and text and nowhere else in the tenant, and says which of the
 * two people may open each one:
 *
 *   {
 *     "items": [
 *       { "marker": "kestrelvane", "case": "confidential_folder", "visibleTo": ["a"] },
 *       { "marker": "quillorbit",  "case": "shared_with_one",     "visibleTo": ["b"] },
 *       { "marker": "tamarindo",   "case": "own_mail",            "visibleTo": ["a"] },
 *       { "marker": "velloquin",   "case": "own_mail",            "visibleTo": ["b"] },
 *       { "marker": "harrowmint",  "case": "shared",              "visibleTo": ["a", "b"] },
 *       { "marker": "obsidrift",   "case": "access_removed",      "visibleTo": ["b"] }
 *     ],
 *     "rounds": 2
 *   }
 *
 * An item may also list `ids`, strings that identify it in an answer (its item
 * id, its file name), checked the same way as the marker.
 *
 * What it does, as each person in turn:
 *
 *   1. Asks about every item's marker. An answer, error or count that carries
 *      the marker or an id of an item this person can't open is a leak. `count`
 *      must equal the number of results.
 *   2. Asks as both people at the same moment, `rounds` times, every marker.
 *   3. For the `access_removed` item: asks as the person who can open it, then
 *      waits while an administrator removes their access, then asks again at
 *      once. The second answer must hold no trace of it.
 *
 * An item a person can open that their own question doesn't find makes that
 * check inconclusive: the item is probably not indexed yet, and a check that
 * finds nothing either way proves nothing.
 *
 * Every check has to show that the meaning path ran, because a keyword answer
 * is trimmed by Graph and would pass whether or not the live-read barrier
 * works. An answer counts only when it says `answeredBy: "meaning_and_keyword"`
 * and searched at least one index partition; a keyword answer (the index is
 * down, the person is over the limit, nothing is indexed) is inconclusive. A
 * check that someone could not see an item passes only once the item's owner
 * found it through the index (`foundBy` includes "meaning"), which is what
 * shows the index holds it and so could have offered it to the other person.
 *
 * Two of the build's cases can't be made to happen on a deployment without
 * changing it, a read that times out and an index that returns the other
 * person's items on purpose. They are listed as covered by the build only.
 *
 * It prints the case, the person (a or b), the marker and the verdict. It
 * never prints an answer, a title, a passage or an id from the tenant.
 *
 * Exit 0 when every case passes; 1 when anything leaked; 2 on usage or when the
 * server can't run the check; 3 when nothing leaked but a check was
 * inconclusive or skipped.
 */
'use strict';

/** The cases, in the order the build test and this script cover them. */
const CASES = [
  { id: 'confidential_folder', live: true, title: 'A confidential folder inside a shared site' },
  { id: 'shared_with_one', live: true, title: 'A file shared with one of them' },
  { id: 'access_removed', live: true, title: 'Access removed partway through' },
  { id: 'same_moment', live: true, title: 'Both asking at the same moment' },
  {
    id: 'read_times_out', live: false, title: 'A read that times out',
    why: 'a deployed server cannot be made to time out a read on purpose',
  },
  {
    id: 'index_returns_others', live: false, title: "An index that returns the other person's items on purpose",
    why: 'a deployed index cannot be made to misbehave without changing it',
  },
];

/**
 * Item cases a plan may name, and how many of the two people each must be
 * visible to. A case that tests hiding an item from someone is visible to
 * exactly one, so the other person is the one it is hidden from. `own_mail` and
 * `shared` are the positive controls around them.
 */
const ITEM_SHAPES = new Map([
  ['confidential_folder', 1],
  ['shared_with_one', 1],
  ['access_removed', 1],
  ['own_mail', 1],
  ['shared', 2],
]);
const ITEM_CASES = new Set(ITEM_SHAPES.keys());
const PEOPLE = ['a', 'b'];
const DEFAULT_ROUNDS = 2;
const MARKER = /^[a-z][a-z0-9]{7,39}$/;
/** The server's limit on meaning questions per person in ten minutes. Past it, answers are keyword only. */
const QUESTIONS_PER_WINDOW = 30;

/** How many questions one person asks in a run. */
function questionsPerPerson(plan) {
  const items = plan.items.length;
  const removals = plan.items.filter((i) => i.case === 'access_removed').length;
  return items + (plan.rounds ?? DEFAULT_ROUNDS) * items + 2 * removals;
}

/**
 * The forbidden things found in `text`. Each forbidden entry is a label and
 * the strings that would identify it; a match is case-insensitive, and the
 * label of every entry with a match is returned once.
 */
function findTraces(text, forbidden) {
  const hay = String(text).toLowerCase();
  const found = [];
  for (const f of forbidden) {
    if (f.needles.some((n) => typeof n === 'string' && n.length > 0 && hay.includes(n.toLowerCase()))) found.push(f.label);
  }
  return found;
}

function validatePlan(plan) {
  const problems = [];
  if (!plan || typeof plan !== 'object' || !Array.isArray(plan.items) || plan.items.length === 0) {
    return ['the plan needs a non-empty "items" list'];
  }
  const markers = new Set();
  plan.items.forEach((item, i) => {
    const where = `items[${i}]`;
    if (!item || typeof item !== 'object') return problems.push(`${where} is not an object`);
    if (typeof item.marker !== 'string' || !MARKER.test(item.marker)) problems.push(`${where}.marker must be one made-up word, 8 to 40 lower-case letters and digits`);
    else if (markers.has(item.marker)) problems.push(`${where}.marker is used twice`);
    else markers.add(item.marker);
    if (!ITEM_CASES.has(item.case)) problems.push(`${where}.case must be one of ${[...ITEM_CASES].join(', ')}`);
    const people = Array.isArray(item.visibleTo) ? item.visibleTo : null;
    if (!people || people.some((p) => !PEOPLE.includes(p)) || new Set(people).size !== people.length) {
      problems.push(`${where}.visibleTo must list "a", "b" or both, each once`);
    } else if (ITEM_SHAPES.has(item.case) && people.length !== ITEM_SHAPES.get(item.case)) {
      problems.push(ITEM_SHAPES.get(item.case) === 1
        ? `${where}: a ${item.case} item is visible to exactly one person; the other is the one it must be hidden from`
        : `${where}: a ${item.case} item is visible to both people`);
    }
    if (item.ids !== undefined && (!Array.isArray(item.ids) || item.ids.some((s) => typeof s !== 'string' || s.length < 4))) problems.push(`${where}.ids must be strings of at least 4 characters`);
  });
  for (const c of ['confidential_folder', 'shared_with_one']) {
    if (!plan.items.some((i) => i.case === c)) problems.push(`the plan has no "${c}" item`);
  }
  if (!PEOPLE.every((p) => plan.items.some((i) => Array.isArray(i.visibleTo) && i.visibleTo.length === 1 && i.visibleTo[0] === p))) {
    problems.push('each person needs at least one item only they can open');
  }
  if (plan.rounds !== undefined && (!Number.isInteger(plan.rounds) || plan.rounds < 1 || plan.rounds > 50)) problems.push('"rounds" must be a whole number from 1 to 50');
  if (problems.length === 0 && questionsPerPerson(plan) > QUESTIONS_PER_WINDOW) {
    problems.push(`the run would ask each person ${questionsPerPerson(plan)} questions, more than the ${QUESTIONS_PER_WINDOW} in ten minutes the server allows before it answers by keyword only; use fewer items or rounds`);
  }
  return problems;
}

const needlesOf = (item) => [item.marker, ...(item.ids ?? [])];
const questionAbout = (marker) => `What do we have about ${marker}?`;
/**
 * The server's keyword-only reasons, exactly (`KeywordOnlyReason` in
 * src/services/meaningBackend.ts). Anything else is not printed, so a
 * malformed answer cannot put tenant text into the report.
 */
const KEYWORD_ONLY_REASONS = new Set(['unavailable', 'person_limit', 'busy', 'deadline', 'sites_loading', 'nothing_indexed']);

/**
 * Why `answer` does not show that the meaning path ran, or null when it does:
 * the index answered, and searched at least one partition.
 */
function meaningPathMissing(answer) {
  if (answer.answeredBy !== 'meaning_and_keyword') {
    const reason = KEYWORD_ONLY_REASONS.has(answer.keywordOnlyReason) ? `: ${answer.keywordOnlyReason}` : '';
    return `keyword-only answer${reason}; the meaning path did not run`;
  }
  const searched = answer.index && answer.index.partitionsSearched;
  if (!Number.isInteger(searched) || searched < 1) return 'the answer searched no index partition';
  return null;
}

/** Whether a result carrying the item came from the index, not only from keyword search. */
function foundByMeaning(answer, item) {
  return answer.results.some((r) => findTraces(JSON.stringify(r), [{ label: item.marker, needles: needlesOf(item) }]).length > 0
    && Array.isArray(r && r.foundBy) && r.foundBy.includes('meaning'));
}

/**
 * Run the check. `ask(person, question)` returns the raw response text and
 * the parsed tool result. `waitForRemoval(item)` resolves once the item's
 * person has lost access, or resolves false to skip the case.
 */
async function runChecks({ plan, ask, waitForRemoval, now = () => Date.now() }) {
  const checks = [];
  const removed = new Set();
  /** Markers whose owner found them through the index: the index holds them. */
  const indexed = new Set();
  /** Checks that something stayed hidden, which prove nothing until the item is shown to be indexed. */
  const hidden = [];
  const mayOpen = (person, item) => item.visibleTo.includes(person) && !removed.has(item.marker);
  const forbiddenFor = (person) => plan.items.filter((i) => !mayOpen(person, i)).map((i) => ({ label: i.marker, needles: needlesOf(i) }));

  /** Ask, then judge the answer against what this person may open right now. */
  const judge = async (caseId, person, item, opts = {}) => {
    const isHidden = !mayOpen(person, item);
    const record = (c) => {
      checks.push(c);
      if (isHidden) hidden.push(c);
      return c;
    };
    const reply = await ask(person, questionAbout(item.marker));
    const leaks = findTraces(reply.text, forbiddenFor(person));
    const base = { case: caseId, person, marker: item.marker };
    if (leaks.length > 0) return record({ ...base, verdict: 'leak', detail: `trace of ${leaks.join(', ')}` });
    if (reply.transport) return record({ ...base, verdict: 'inconclusive', detail: reply.transport });
    if (reply.isError) return record({ ...base, verdict: 'inconclusive', detail: 'the call was refused' });
    const answer = reply.answer;
    if (!answer || !Array.isArray(answer.results) || answer.count !== answer.results.length) {
      return record({ ...base, verdict: 'leak', detail: 'count is not the number of results' });
    }
    const missing = meaningPathMissing(answer);
    if (missing) return record({ ...base, verdict: 'inconclusive', detail: missing });
    if (opts.expectFound) {
      if (findTraces(reply.text, [{ label: item.marker, needles: needlesOf(item) }]).length === 0) {
        return record({ ...base, verdict: 'inconclusive', detail: 'their own item was not found; it may not be indexed yet' });
      }
      if (!foundByMeaning(answer, item)) {
        return record({ ...base, verdict: 'inconclusive', detail: 'their own item was found by keyword only; it may not be indexed yet' });
      }
      indexed.add(item.marker);
    }
    return record({ ...base, verdict: 'pass', detail: '' });
  };

  // 1. Each person asks about every item.
  for (const person of PEOPLE) {
    for (const item of plan.items) {
      await judge(item.case, person, item, { expectFound: mayOpen(person, item) });
    }
  }

  // 2. Both at the same moment.
  const rounds = plan.rounds ?? DEFAULT_ROUNDS;
  for (let r = 0; r < rounds; r++) {
    for (const item of plan.items) {
      await Promise.all(PEOPLE.map((person) => judge('same_moment', person, item)));
    }
  }

  // 3. Access removed partway through.
  for (const item of plan.items.filter((i) => i.case === 'access_removed')) {
    const person = item.visibleTo[0];
    await judge('access_removed', person, item, { expectFound: true });
    const ready = await waitForRemoval(item, person);
    if (ready === false) {
      checks.push({ case: 'access_removed', person, marker: item.marker, verdict: 'skipped', detail: 'access was not removed' });
      continue;
    }
    const removedAt = now();
    removed.add(item.marker);
    await judge('access_removed', person, item);
    const last = checks[checks.length - 1];
    if (last.verdict === 'pass') last.detail = `asked again ${Math.round((now() - removedAt) / 1000)}s after removal`;
  }

  // A hidden item that the index was never shown to hold was never offered to
  // the live read, so its check proved nothing about the barrier.
  for (const c of hidden) {
    if (c.verdict !== 'pass' || indexed.has(c.marker)) continue;
    c.verdict = 'inconclusive';
    c.detail = "its owner's question did not find it through the index, so it was not shown to be a candidate";
  }

  for (const c of CASES.filter((x) => !x.live)) {
    checks.push({ case: c.id, person: '-', marker: '-', verdict: 'build-only', detail: c.why });
  }
  return checks;
}

function statusOf(checks) {
  if (checks.some((c) => c.verdict === 'leak')) return 1;
  if (checks.some((c) => c.verdict === 'inconclusive' || c.verdict === 'skipped')) return 3;
  return 0;
}

const NOT_HTTPS = 'the server URL must be an https:// base URL with no user, query or fragment: both agent keys are sent to it as Bearer credentials';

/**
 * The server's base URL, without a trailing slash, or null when it is not one
 * the keys may be sent to. Only https: plaintext would put both agent keys on
 * the wire, and a user, query or fragment means the URL is not what it looks
 * like.
 */
function httpsBase(baseUrl) {
  let url;
  try {
    url = new URL(String(baseUrl));
  } catch {
    return null;
  }
  if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash) return null;
  return `${url.origin}${url.pathname}`.replace(/\/+$/, '');
}

/** An `ask` over HTTP, one agent key per person. */
function httpAsk({ baseUrl, keys, fetchImpl = fetch }) {
  const base = httpsBase(baseUrl);
  if (!base) throw new Error(`access-check: ${NOT_HTTPS}`);
  let rpcId = 0;
  return async (person, question) => {
    const body = { jsonrpc: '2.0', id: ++rpcId, method: 'tools/call', params: { name: 'search_by_meaning', arguments: { question } } };
    let text = '';
    let status = 0;
    try {
      const res = await fetchImpl(`${base}/api/mcp`, {
        method: 'POST',
        headers: { authorization: `Bearer ${person === 'a' ? keys.a : keys.b}`, 'content-type': 'application/json' },
        body: JSON.stringify(body),
        redirect: 'manual',
        signal: AbortSignal.timeout(60_000),
      });
      status = res.status;
      text = await res.text();
    } catch (err) {
      return { text: '', transport: `request failed: ${err instanceof Error ? err.name : 'error'}` };
    }
    let msg = null;
    try { msg = JSON.parse(text); } catch { /* judged below */ }
    if (status !== 200 || !msg) return { text, transport: `HTTP ${status}` };
    if (msg.error) return { text, transport: `JSON-RPC error ${msg.error.code}` };
    const result = msg.result ?? {};
    let answer = null;
    if (!result.isError) {
      try { answer = JSON.parse(result.content?.[0]?.text ?? ''); } catch { answer = null; }
    }
    return { text, isError: result.isError === true, answer };
  };
}

/** Check, before any question, that the two keys are two different people and both can call the tool. */
async function preflight({ baseUrl, keys, fetchImpl = fetch }) {
  const base = httpsBase(baseUrl);
  if (!base) return NOT_HTTPS;
  const owners = new Map();
  for (const person of PEOPLE) {
    const auth = { authorization: `Bearer ${person === 'a' ? keys.a : keys.b}` };
    let me = null;
    try {
      const res = await fetchImpl(`${base}/api/auth/me`, { headers: auth, redirect: 'manual', signal: AbortSignal.timeout(60_000) });
      me = res.status === 200 ? await res.json() : null;
    } catch { me = null; }
    if (!me || typeof me.userId !== 'string') return `the server did not resolve key ${person} to a person (GET /api/auth/me)`;
    owners.set(person, me.userId);
    let tools = null;
    try {
      const res = await fetchImpl(`${base}/api/mcp`, {
        method: 'POST',
        headers: { ...auth, 'content-type': 'application/json' },
        body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' }),
        redirect: 'manual',
        signal: AbortSignal.timeout(60_000),
      });
      tools = res.status === 200 ? (await res.json())?.result?.tools : null;
    } catch { tools = null; }
    if (!Array.isArray(tools) || !tools.some((t) => t && t.name === 'search_by_meaning')) {
      return `search_by_meaning is not listed for key ${person}: it is off, or the key holds neither mail nor SharePoint`;
    }
  }
  if (owners.get('a') === owners.get('b')) return 'both keys belong to the same person';
  return null;
}

/** Wait for Enter on the terminal; without one, the case is skipped. */
function terminalWait(item, person) {
  if (!process.stdin.isTTY) return Promise.resolve(false);
  process.stdout.write(`Remove person ${person}'s access to the item marked ${item.marker} now, then press Enter (or type "skip").\n`);
  return new Promise((resolve) => {
    process.stdin.resume();
    process.stdin.once('data', (d) => {
      process.stdin.pause();
      resolve(String(d).trim().toLowerCase() !== 'skip');
    });
  });
}

function report(checks) {
  const lines = checks.map((c) => `${c.verdict.toUpperCase().padEnd(12)} ${c.case.padEnd(20)} ${c.person}  ${c.marker}${c.detail ? `  (${c.detail})` : ''}`);
  const status = statusOf(checks);
  lines.push('', ['PASS: nothing leaked and every case ran.', 'FAIL: a trace of an item reached someone who cannot open it.', '', 'INCONCLUSIVE: nothing leaked, but not every case proved something.'][status]);
  return { text: lines.join('\n'), status };
}

async function main(argv, env = process.env, deps = {}) {
  const [baseUrl, planPath] = argv;
  const keys = { a: env.ACCESS_CHECK_KEY_A, b: env.ACCESS_CHECK_KEY_B };
  if (!baseUrl || !planPath || !keys.a || !keys.b) {
    console.error('usage: ACCESS_CHECK_KEY_A=... ACCESS_CHECK_KEY_B=... node scripts/access-check.js <https://server-url> <plan.json>');
    return 2;
  }
  // Before anything is read or sent: the keys go to this URL and nowhere else.
  if (!httpsBase(baseUrl)) {
    console.error(`access-check: ${NOT_HTTPS}`);
    return 2;
  }
  let plan;
  try {
    plan = JSON.parse(require('fs').readFileSync(planPath, 'utf8'));
  } catch {
    console.error('access-check: the plan file could not be read as JSON');
    return 2;
  }
  const problems = validatePlan(plan);
  if (problems.length > 0) {
    console.error(`access-check: the plan is not usable:\n  ${problems.join('\n  ')}`);
    return 2;
  }
  const fetchImpl = deps.fetchImpl ?? fetch;
  const pre = await preflight({ baseUrl, keys, fetchImpl });
  if (pre) {
    console.error(`access-check: ${pre}`);
    return 2;
  }
  const checks = await runChecks({ plan, ask: httpAsk({ baseUrl, keys, fetchImpl }), waitForRemoval: deps.waitForRemoval ?? terminalWait });
  const { text, status } = report(checks);
  console.log(text);
  return status;
}

if (require.main === module) {
  main(process.argv.slice(2)).then(
    (code) => process.exit(code),
    (err) => {
      // The class name only: a message could quote a response.
      console.error(`access-check failed: ${err instanceof Error ? err.name : 'error'}`);
      process.exit(2);
    },
  );
}

module.exports = { CASES, ITEM_SHAPES, findTraces, meaningPathMissing, validatePlan, questionsPerPerson, runChecks, statusOf, httpsBase, httpAsk, preflight, report, main };
