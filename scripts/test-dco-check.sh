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

start; commit a "signed

${SIGN}"
got=0; bash "${CHECK}" no-such-ref HEAD >/dev/null 2>&1 || got=$?
if [ "${got}" -eq 2 ]; then echo 'ok: unknown base exits 2'; else echo "FAILED: unknown base (got ${got})" >&2; failed=1; fi

exit "${failed}"
