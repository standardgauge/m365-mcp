# Dependabot: what merges on its own

Dependabot watches three ecosystems here (`.github/dependabot.yml`): npm, the
Docker base images, and the GitHub Actions the workflows use. Its pull requests
used to wait for a person, and mostly waited forever: they piled up, went stale,
and were closed unmerged. This page is the rule that lets the routine ones land
without anyone touching them, and keeps the rest in front of a person.

## The rule

A Dependabot pull request is squash-merged by
[`dependabot-auto-merge.yml`](../.github/workflows/dependabot-auto-merge.yml)
when all of these hold:

| Ecosystem | Merges on its own | Waits for a person |
|---|---|---|
| npm | every package in it moves by a patch or minor | any major, or an entry with no update type |
| GitHub Actions | patch or minor | any major |
| Docker | patch, or a digest-only rebuild of the same tag | minor and major, including the Functions runtime image |

and, for every one of them:

- Dependabot opened it, from a branch in this repository, against `main`, and
  it is not a draft or labelled `do-not-merge`;
- every commit on it is Dependabot's own. If a person pushes a fix onto a
  Dependabot branch, that pull request waits for review like any other;
- every check run on its head commit finished as a success (or skipped), not
  only the ones `main` requires, and every check `main` requires is among
  them;
- its head contains the current tip of `main`. The ruleset doesn't require
  branches to be up to date, so GitHub will merge a stale head, and checks
  that passed on an older `main` say nothing about the commit the merge makes.
  A stale pull request gets one `@dependabot rebase` comment, made with the
  merge token (Dependabot only takes commands from someone with write access),
  and merges once the rebased head's checks pass. Only an earlier request made
  by that same token stops it asking again: anyone can comment on this public
  repository, and Dependabot ignores a stranger's command, so a stranger's
  comment can't stand in for the workflow's. With an App token, whose login the
  workflow can't read from `/user`, it asks again on every run that finds the
  head stale.

**Majors never merge on their own.** TypeScript and the React packages don't
even get major pull requests (`ignore` in `dependabot.yml`): those upgrades need
code changes and are done as their own piece of work, as the Node major already
is.

The decision is `scripts/dependabot-merge-policy.sh`, which reads the
`updated-dependencies` block Dependabot writes into every commit message;
`scripts/test-dependabot-merge-policy.sh` is its test, run in CI. The other
gates are in `scripts/dependabot-auto-merge.sh`, tested by
`scripts/test-dependabot-auto-merge.sh` against canned API answers. The workflow runs from `main`
whenever CI, the release workflow or the IaC scan finishes on a Dependabot
branch, so whichever finishes last finds everything green. It never checks out
the pull request's code. A manual dispatch with a pull request number evaluates
one by hand. Each run's summary says what it decided and why.

To keep one pull request out of it, label it `do-not-merge`.

## What makes this safe enough

Three things, and it is worth being plain that this is all of it:

1. **The 7-day cooldown.** Dependabot proposes a version only after it has
   been public for a week, so a compromised or yanked release usually has been
   caught upstream before it gets here.
2. **Every check passing.** Type checks, lint, the full test suites, the
   dependency audit, the secrets scan, CodeQL, and the container boot test,
   which builds the image and refuses one that runs as root.
3. **Patch and minor only.** Breaking changes are announced by majors, and
   those always wait.

Where the cooldown does not apply:

- **Security updates** skip the cooldown by design: the point is to ship a fix
  for a known vulnerability. A patch or minor security update merges as soon as
  its checks pass.
- **Docker digest rebuilds** often carry no publication date, and Dependabot
  then says on the pull request that it could not apply the cooldown. The
  digest rebuilds merged on their own are of the same tag.

None of this reads the change. A malicious patch release that passes every test
and waited out a week would merge. The checks catch breakage, not intent.

## The merge token

The merge is made with a repository secret, `DEPENDABOT_MERGE_TOKEN`, not with
the workflow's own `GITHUB_TOKEN`. GitHub starts no workflows for a push made
with `GITHUB_TOKEN`, so a commit merged that way never gets its CI run on
`main`: `deploy.yml` never sees it, and `release.yml` refuses to release from
it, since a release has to be a commit with a passing CI push run
([releasing](releasing.md)).

Make it a fine-grained personal access token (or a GitHub App installation
token) limited to this repository, with **Contents: read and write** and
**Pull requests: read and write**, and nothing else (Pull requests write
also covers the `@dependabot rebase` comment on a stale one). Prefer the
personal access token: Dependabot acts on commands from people with write
access, and may ignore one an app posts, which would leave a stale pull
request waiting for a person. Store it as an Actions secret:

```bash
gh secret set DEPENDABOT_MERGE_TOKEN --repo <owner>/m365-mcp
```

Merges show up as made by the token's account. Until the secret exists, a pull
request that passes every gate fails the auto-merge run with an error saying
so, rather than merging the wrong way or sitting quietly. Give the token an
expiry and renew it before then; an expired token fails the same way.

The workflow does not run in forks.

## DCO sign-off on Dependabot's commits

Every commit in a pull request needs a sign-off from its author
([CONTRIBUTING.md](../CONTRIBUTING.md)). GitHub writes Dependabot's commits as
author `dependabot[bot] <49699333+dependabot[bot]@users.noreply.github.com>`
and signs them off as `dependabot[bot] <support@github.com>`, so the address
check refused every one of them. `scripts/dco-check.sh` lets those commits
through when, and only when, the pull request was opened by `dependabot[bot]`
(CI passes that login in as `DCO_PR_AUTHOR`), the commit has Dependabot's
author address and GitHub's committer address, and it carries the
`support@github.com` sign-off. Anyone else's commit on the same branch still
needs its own sign-off, and a pull request from anyone else that borrows
Dependabot's address as its author is checked like any other.
