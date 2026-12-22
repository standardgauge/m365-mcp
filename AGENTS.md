# Working in this repository

Notes for anyone, human or agent, changing this code. The README covers what
the server is and how to deploy it; this file covers how changes are made.

## Build and check

```bash
npm ci
npx tsc --noEmit          # type check
npx tsc -p tsconfig.admin.json  # type check the admin UI and its tests
npx tsc -p tsconfig.contract.json  # type check the index contract kit in src/contract
npx eslint . --max-warnings 0   # lint, admin UI included; warnings fail, see below
npm test                  # Jest, the whole server suite
npm run test:admin        # Vitest + React Testing Library, the admin UI suite
bash scripts/identifier-scan.sh   # no deployment-specific names in the tree
bash scripts/test-dco-check.sh    # the DCO check still refuses what it should
bash scripts/test-dependabot-merge-policy.sh  # the Dependabot merge policy holds majors
bash scripts/test-dependabot-auto-merge.sh    # the Dependabot merge gates hold a stale head
bash scripts/dco-check.sh origin/main HEAD  # every commit signed off by its author
bash scripts/release-check.sh     # CHANGELOG.md structure and package.json version
bash scripts/bicep-snapshots.sh   # the templates still deploy what infra/snapshots/ says
```

Run all of them before opening a pull request. The snapshot check needs the
Bicep CLI at the version CI pins; a change under `infra/` that alters what a
template deploys regenerates the snapshots (`infra/snapshots/README.md`). The admin UI's component
tests live in `src/admin/__tests__/` and run in jsdom; the server's Jest suite
in `src/__tests__/` does not see them. Jest restarts a worker that has grown
past 512 MB between test files (`workerIdleMemoryLimit` in `package.json`):
ts-jest workers grow with every file they compile, and three of them left
alone reach 3.8 GiB over the whole suite, which gets them killed in a 4 GiB
container. With the limit the suite peaks near 1.8 GiB and finishes sooner.
Don't remove it to save the restarts. In a smaller container, run
`npm test -- --maxWorkers=2`. CI runs the same set plus a
dependency audit, a secrets scan, CodeQL, a DCO sign-off check on every commit
in a pull request (`CONTRIBUTING.md`), the two-replica check
(`dev/two-replica-check.js` against Azurite; run it locally with `npx
azurite-table --inMemoryPersistence --silent &` then `npm run build && npm run
check:two-replica` when you touch sessions, sign-in or Table Storage), and a container boot test that fails if
the image runs anything as root or if its installer surface fails its release
gates (`docs/installer-release-gates.md`).

## Lint warnings are failures

`npx eslint .` reports zero warnings on `main`, and CI runs it with
`--max-warnings 0` so it stays that way. The security rules
(`eslint-plugin-security`) are configured at `warn` because they are
heuristics, not proofs: `security/detect-object-injection` fires on every
`obj[key]` where `key` is a variable, and most of those index a lookup map by a
key from a constant list or type union.

When one fires on your change, do one of two things:

- Fix it. Look a caller-supplied name up in a `Map`, not a plain object, so
  there is no prototype chain to walk. Type a value instead of reaching for
  `any`.
- Suppress it on that one line with the reason attached:
  `// eslint-disable-next-line security/detect-object-injection -- key iterates
  the FIELDS constant`. The reason is the review artefact; a bare disable, a
  file-wide disable, or a disable without `--` is a finding.

A disable that no longer suppresses anything is itself a warning and fails the
build. Delete it rather than leave it.

## How a change lands

- One topic per pull request. A reviewer asked for a verdict on a stack of
  unrelated changes can only decline.
- The pull request title or body carries the tracker identifier the work is
  done under (for example `PROJ-123`). Automation discovers pull requests by that
  string; without it the change is not reviewed.
- `main` is protected: pull request required, the CI checks required, squash
  merges only, no force pushes. Nothing lands on `main` without a pull request,
  including from maintainers.
- Sign off every commit, merges included (`git commit -s`, `git merge
  --signoff`). The sign-off address must match the author, and only a trailer
  in the message's last paragraph counts (`CONTRIBUTING.md`).
- Every finding in a review gets an explicit answer on the thread: fixed (with
  the commit), rebutted (with the evidence), or deferred (with the ticket).
  Silence on a finding reads as not having read the review.

## Deployments track this repository exactly

Organisations run this server from their own fork, in their own Azure
subscription and Entra tenant. A deploying fork's `main` is always equal to this
repository's `main`: it carries no commits of its own. Everything that differs
between deployments lives outside the tree, in that fork's repository variables
and secrets (`.github/workflows/deploy.yml` documents them) and in the Container
App's own configuration.

Consequences for a change here:

- Anything that reaches the tree reaches every tracking deployment on its next
  sync, and a tracking deployment deploys it as soon as CI passes there. Treat
  `main` as production.
- A change that alters behaviour adds its line under `## [Unreleased]` in
  `CHANGELOG.md`. Anything a deployment must do before rolling forward (a
  consent, a setting, a Bicep change) goes under **Upgrade notes** and makes
  the next release major (`docs/releasing.md`). `scripts/release-check.sh`
  checks the file's structure.
- Never add a scope to `GRAPH_SCOPES` for one deployment's benefit. A scope a
  tenant has not consented to makes `acquireTokenSilent` throw
  `interaction_required` and breaks every tool call for signed-in users on
  every other deployment. Permissions are granted at the app registration.
- The container port is pinned in three places (the Dockerfile, the Bicep
  `targetPort`, each deploy workflow's `CONTAINER_PORT`) and
  `src/__tests__/containerPortInvariant.test.ts` holds them together. Change all
  of them or none.
- Nothing about any particular deployment belongs in the tree: no hostnames,
  resource names, people, mail domains or tracker ids in docs, fixtures or
  comments. `scripts/identifier-scan.sh` is the gate; fixtures use
  `example.com`, `fabrikam.com` and the like.

## Docs

`docs/` explains the code and how to operate an instance. A design note that
only makes sense with the history of one deployment does not go here.
