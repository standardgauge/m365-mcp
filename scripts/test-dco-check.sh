#!/usr/bin/env bash
# test-dco-check.sh: runs dco-check.sh against small throwaway repositories and
# fails if it passes a range it should refuse, or the other way round.
set -euo pipefail

CHECK="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)/dco-check.sh"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT
export GIT_CONFIG_GLOBAL=/dev/null GIT_CONFIG_SYSTEM=/dev/null
SIGN='Signed-off-by: A Person <a@example.com>'
failed=0

start() {
  rm -rf "${WORK}/r"
  git init -q -b main "${WORK}/r"
  cd "${WORK}/r"
  git config user.name 'A Person'
  git config user.email a@example.com
  echo base > base && git add base && git commit -q -m base
  git tag base
}

commit() { # file, message
  echo "$1" > "$1" && git add "$1" && git commit -q -m "$2"
}

expect() { # wanted exit status, case name
  local got=0
  bash "${CHECK}" base HEAD >/dev/null 2>&1 || got=$?
  if [ "${got}" -eq "$1" ]; then
    echo "ok: $2"
  else
    echo "FAILED: $2 (wanted exit $1, got ${got})" >&2
    failed=1
  fi
}

side_branch() { # leaves main and side apart, both signed
  git checkout -q -b side base && commit side "side

${SIGN}"
  git checkout -q main && commit main "main

${SIGN}"
}

start; commit a "signed

${SIGN}"
expect 0 'signed commit passes'

start; commit a 'unsigned'
expect 1 'unsigned commit is refused'

start; commit a 'signed by someone else

Signed-off-by: B Person <b@example.com>'
expect 1 'sign-off by someone else is refused'

start; commit a "body only

${SIGN}

This last paragraph makes the line above prose."
expect 1 'sign-off in the body is refused'

start; commit a "with other trailers

Reviewed-by: B Person <b@example.com>
${SIGN}"
expect 0 'sign-off among other trailers passes'

start; side_branch; git merge -q --no-ff -m 'merge side' side
expect 1 'unsigned merge is refused'

start; side_branch; git merge -q --no-ff --signoff -m 'merge side' side
expect 0 'signed merge passes'

# The squash commit GitHub writes on main. Its default body lists the branch
# commits, so their trailers end up as prose unless the merger ends the body
# with one.
SQUASH="Subject (#1)

* first

${SIGN}

* second

${SIGN}"

start; commit a "${SQUASH}"
expect 0 'squash body ending in its sign-off passes'

start; commit a "${SQUASH}

Co-authored-by: B Person <b@example.com>"
expect 1 'squash body whose sign-offs are not the last paragraph is refused'

start; commit a 'squash with a custom body'
expect 1 'squash with an unsigned custom body is refused'

# Dependabot's own commits: authored by the bot's noreply address, committed
# by GitHub, signed off as support@github.com.
BOT_SIGN='Signed-off-by: dependabot[bot] <support@github.com>'
bot_commit() { # file, message
  echo "$1" > "$1" && git add "$1"
  GIT_AUTHOR_NAME='dependabot[bot]' \
  GIT_AUTHOR_EMAIL='49699333+dependabot[bot]@users.noreply.github.com' \
  GIT_COMMITTER_NAME='GitHub' GIT_COMMITTER_EMAIL='noreply@github.com' \
    git commit -q -m "$2"
}

expect_as() { # pull request author, wanted exit status, case name
  local got=0
  DCO_PR_AUTHOR="$1" bash "${CHECK}" base HEAD >/dev/null 2>&1 || got=$?
  if [ "${got}" -eq "$2" ]; then
    echo "ok: $3"
  else
    echo "FAILED: $3 (wanted exit $2, got ${got})" >&2
    failed=1
  fi
}

start; bot_commit a "Bump a from 1.0.0 to 1.0.1

${BOT_SIGN}"
expect_as 'dependabot[bot]' 0 'Dependabot commit on a Dependabot pull request passes'
expect 1 'Dependabot commit with no pull request author is refused'
expect_as 'someone' 1 'Dependabot-authored commit on another pull request is refused'

start; bot_commit a 'Bump a from 1.0.0 to 1.0.1'
expect_as 'dependabot[bot]' 1 'unsigned Dependabot commit is refused'

start; bot_commit a "Bump a from 1.0.0 to 1.0.1

Signed-off-by: B Person <b@example.com>"
expect_as 'dependabot[bot]' 1 'Dependabot commit signed off by someone else is refused'

start; commit a "Bump a from 1.0.0 to 1.0.1

${BOT_SIGN}"
expect_as 'dependabot[bot]' 1 'person signing off as Dependabot is refused'

start; echo a > a && git add a
GIT_AUTHOR_NAME='dependabot[bot]' \
GIT_AUTHOR_EMAIL='49699333+dependabot[bot]@users.noreply.github.com' \
  git commit -q -m "Bump a from 1.0.0 to 1.0.1

${BOT_SIGN}"
expect_as 'dependabot[bot]' 1 'Dependabot author committed by someone other than GitHub is refused'

start; bot_commit a "Bump a from 1.0.0 to 1.0.1

${BOT_SIGN}"
commit b 'fix lint after the bump'
expect_as 'dependabot[bot]' 1 'unsigned commit pushed on a Dependabot branch is refused'

start; bot_commit a "Bump a from 1.0.0 to 1.0.1

${BOT_SIGN}"
commit b "fix lint after the bump

${SIGN}"
expect_as 'dependabot[bot]' 0 'signed commit pushed on a Dependabot branch passes'

start; commit a "signed

${SIGN}"
got=0; bash "${CHECK}" no-such-ref HEAD >/dev/null 2>&1 || got=$?
if [ "${got}" -eq 2 ]; then echo 'ok: unknown base exits 2'; else echo "FAILED: unknown base (got ${got})" >&2; failed=1; fi

exit "${failed}"
