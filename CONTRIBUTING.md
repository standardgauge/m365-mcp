# Contributing

## Pull requests are open

This is the development repository: every change lands here first and every
deployment tracks it. Outside pull requests are welcome.

The project is AGPL-3.0, your contribution is published under AGPL-3.0, and
your copyright stays yours. There is no separate agreement to sign.

### What you agree to

Standard Gauge, LLC doesn't offer a commercial licence for this server today,
but it is open to it and may offer one later, alongside the AGPL. That only
works if it has permission to license every line that way. So by opening a pull
request you:

- contribute your change under AGPL-3.0, and
- give Standard Gauge, LLC a perpetual, worldwide, non-exclusive, royalty-free,
  irrevocable licence to use, modify and distribute your change, and to license
  it to others under other terms, a commercial licence included.

You can still use your own work however you like. If you can't agree to the
second point, open an issue describing the change instead.

Opening the pull request also confirms that you can give both permissions for
**everything in it**: your own work, anything your employer owns, and any
commit or code written by someone else. A co-author's `Signed-off-by` doesn't
cover this. The sign-off certifies the right to submit under the project's
open-source licence, not the second permission. If part of the pull request is
owned by someone you can't speak for, say so in the pull request. A maintainer
gets that rights holder's written agreement to these terms, on the pull
request, before merging, or the work comes out of the pull request.

Each commit also carries a sign-off.

### Sign your commits

```bash
git commit -s -m "Fix the thing"
```

which appends a trailer naming you:

```text
Signed-off-by: Your Name <you@example.com>
```

A merge commit needs one too, since resolving a conflict writes new lines. If
you merge `main` into your branch rather than rebasing, sign the merge:

```bash
git merge --signoff origin/main
```

The trailer has to be a real one, in the last paragraph of the message. A
`Signed-off-by` line followed by another paragraph is prose, and the check
does not count it.

The address has to match the commit author. By adding it you certify the
[Developer Certificate of Origin 1.1](https://developercertificate.org/): that
you wrote the change, or otherwise have the right to submit it under this
project's licence. The one exception is Dependabot, whose commits GitHub signs
off under a different address than it authors them;
[docs/dependabot.md](docs/dependabot.md#dco-sign-off-on-dependabots-commits)
has the narrow conditions.

Check a range before you push:

```bash
bash scripts/dco-check.sh origin/main HEAD
```

CI runs the same script on every pull request, as the `DCO Sign-off` job, over
the commits between the pull request's base and head.

**If your employer owns the code you write, the sign-off says you have their
permission to send it, and opening the pull request says they agree to both
permissions in [What you agree to](#what-you-agree-to).** Some employers
restrict contributing to AGPL projects specifically, or won't grant the second
permission. Find that out before you write the change rather than after.

An unsigned commit is a mechanical problem with a mechanical fix: `git commit
--amend -s` for the last one (a merge commit included), or rebase and sign the
range. It is not a judgement about the change.

### How a change lands

A change that alters behaviour adds a line under `## [Unreleased]` in
[CHANGELOG.md](CHANGELOG.md), and anything a deployment has to do before it
rolls forward goes under **Upgrade notes** there ([releases](docs/releasing.md)).

[AGENTS.md](AGENTS.md) has the rest: one topic per pull request, the checks to
run first, and how review findings get answered. It applies to everyone,
including maintainers.

## What is useful

**Issues are welcome and are read.** Bug reports, reproductions, documentation
that is wrong or missing, and questions about deploying this into a tenant are
all worth filing. [New issue](https://github.com/standardgauge/m365-mcp/issues/new/choose)
offers a form for each: a bug, a feature or control request, and a deployment
question.

**Security issues go to [SECURITY.md](SECURITY.md), not to the issue tracker.**

**Forks are expected.** The deployment model is that you run your own instance
from your own fork, in your own Azure subscription and Entra tenant. The
licence permits that and nothing here discourages it.

## If you are filing a bug

Include the release you run and the commit the running instance reports at `/health`, what you called,
what you expected, and what happened. If it involves a permission or a deny
rule, say which, because most surprising behaviour in this server is a policy
evaluating exactly as configured.

## Licence

This project is AGPL-3.0. By filing an issue you are not assigning anything; by
opening a pull request you are contributing on the terms in
[What you agree to](#what-you-agree-to).
