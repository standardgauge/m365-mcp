#!/usr/bin/env bash
# test-dependabot-merge-policy.sh: runs dependabot-merge-policy.sh against
# commit messages shaped like the ones Dependabot writes, and fails if it lets
# through an update it should hold, or holds one it should let through.
set -euo pipefail

POLICY="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)/dependabot-merge-policy.sh"
failed=0

# entry <name> [update-type]: one updated-dependencies entry
entry() {
  printf -- '- dependency-name: %s\n  dependency-version: 1.2.3\n  dependency-type: direct:production\n' "$1"
  if [ -n "${2:-}" ]; then printf '  update-type: version-update:semver-%s\n' "$2"; fi
}

# message <entry>...: a commit message around a metadata block, one argument
# per entry (command substitution strips each entry's last newline)
message() {
  printf 'Bump things\n\nRelease notes and links.\n\n---\nupdated-dependencies:\n'
  printf '%s\n' "$@"
  printf '...\n\nSigned-off-by: dependabot[bot] <support@github.com>\n'
}

expect() { # wanted exit status, case name, branch, title, message
  local got=0
  bash "${POLICY}" "$3" "$4" <<< "$5" >/dev/null 2>&1 || got=$?
  if [ "${got}" -eq "$1" ]; then
    echo "ok: $2"
  else
    echo "FAILED: $2 (wanted exit $1, got ${got})" >&2
    failed=1
  fi
}

NPM=dependabot/npm_and_yarn/dev-deps-496651a5e7
ACT=dependabot/github_actions/trufflesecurity/trufflehog-3.99.2
DOCK=dependabot/docker/azure-functions/node-4.1056.250-3-node22

expect 0 'npm group of patches and minors merges' "${NPM}" 'Bump the dev-deps group with 2 updates' \
  "$(message "$(entry eslint minor)" "$(entry rimraf patch)")"
expect 1 'npm group with one major is held' "${NPM}" 'Bump the dev-deps group with 2 updates' \
  "$(message "$(entry eslint minor)" "$(entry typescript major)")"
expect 0 'single npm patch merges' dependabot/npm_and_yarn/vite-6.4.6 'Bump vite from 6.4.5 to 6.4.6' \
  "$(message "$(entry vite patch)")"
expect 1 'npm entry with no update-type is held' "${NPM}" 'Bump uuid and @azure/msal-node' \
  "$(message "$(entry uuid)")"

expect 0 'actions minor merges' "${ACT}" 'Bump trufflesecurity/trufflehog from 3.95.8 to 3.99.2' \
  "$(message "$(entry trufflesecurity/trufflehog minor)")"
expect 1 'actions major is held' dependabot/github_actions/docker/setup-buildx-action-4.4.1 \
  'Bump docker/setup-buildx-action from 3.12.0 to 4.4.1' \
  "$(message "$(entry docker/setup-buildx-action major)")"

expect 0 'docker patch merges' "${DOCK}" 'Bump azure-functions/node from 4.1055.300-8-node22 to 4.1055.300-10-node22' \
  "$(message "$(entry azure-functions/node patch)")"
expect 1 'docker minor is held' "${DOCK}" 'Bump azure-functions/node from 4.1055.300-8-node22 to 4.1056.250-3-node22' \
  "$(message "$(entry azure-functions/node minor)")"
# shellcheck disable=SC2016 # the backticks are literal, as Dependabot writes them
expect 0 'docker digest bump merges' dependabot/docker/docker/library/node-de170b3 \
  'Bump docker/library/node from `c3de60b` to `de170b3`' \
  "$(message "$(entry docker/library/node)")"
expect 1 'docker entry with no update-type and a tag title is held' dependabot/docker/docker/library/node-24-slim \
  'Bump docker/library/node from 22-slim to 24-slim' \
  "$(message "$(entry docker/library/node)")"

expect 1 'unknown ecosystem is held' dependabot/pip/requests-2.0.1 'Bump requests from 2.0.0 to 2.0.1' \
  "$(message "$(entry requests patch)")"
expect 1 'a branch that is not Dependabot is held' feature/bump 'Bump vite from 6.4.5 to 6.4.6' \
  "$(message "$(entry vite patch)")"
expect 1 'no metadata block is held' "${NPM}" 'Bump vite' 'Bump vite

Signed-off-by: dependabot[bot] <support@github.com>'
expect 1 'unterminated metadata block is held' "${NPM}" 'Bump vite' \
  "$(printf 'Bump vite\n\n---\nupdated-dependencies:\n%s' "$(entry vite patch)")"
expect 1 'empty metadata block is held' "${NPM}" 'Bump vite' \
  "$(printf 'Bump vite\n\n---\nupdated-dependencies:\n...\n')"

got=0; bash "${POLICY}" only-one-arg < /dev/null >/dev/null 2>&1 || got=$?
if [ "${got}" -eq 2 ]; then echo 'ok: bad usage exits 2'; else echo "FAILED: bad usage (got ${got})" >&2; failed=1; fi

exit "${failed}"
