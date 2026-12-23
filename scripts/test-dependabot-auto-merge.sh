#!/usr/bin/env bash
# test-dependabot-auto-merge.sh: runs dependabot-auto-merge.sh against a stand-in
# `gh` that serves canned API responses, and fails if it merges a pull request
# it should leave, or leaves one it should merge. The policy script it calls is
# the real one.
set -euo pipefail

SCRIPT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)/dependabot-auto-merge.sh"
WORK="$(mktemp -d)"
trap 'rm -rf "${WORK}"' EXIT
failed=0

REPO=example/m365-mcp
SHA=1111111111111111111111111111111111111111
BRANCH=dependabot/npm_and_yarn/vite-6.4.6
BOT='49699333+dependabot[bot]@users.noreply.github.com'

# The stand-in gh. `gh api PATH` answers from $FIXTURES/<PATH with / ? = & as _>
# and applies --jq; a POST and `gh pr merge` are only logged, with the token
# they were made with.
mkdir -p "${WORK}/bin"
cat > "${WORK}/bin/gh" <<'GH'
#!/usr/bin/env bash
set -euo pipefail
if [ "$1" = pr ]; then echo "MERGE token=${GH_TOKEN} $*" >> "${FIXTURES}/calls"; exit 0; fi
shift
method=GET; expr=''; path=''
while [ $# -gt 0 ]; do
  case "$1" in
    --paginate) shift ;;
    --jq) expr="$2"; shift 2 ;;
    -X|--method) method="$2"; shift 2 ;;
    -f|-F) shift 2 ;;
    *) path="$1"; shift ;;
  esac
done
if [ "${method}" != GET ]; then echo "${method} token=${GH_TOKEN} ${path}" >> "${FIXTURES}/calls"; exit 0; fi
file="${FIXTURES}/$(tr '/?=&' '____' <<< "${path}")"
[ -f "${file}" ] || { echo "stand-in gh: no fixture for ${path}" >&2; exit 1; }
if [ -n "${expr}" ]; then jq -r "${expr}" "${file}"; else cat "${file}"; fi
GH
chmod +x "${WORK}/bin/gh"

fixture() { printf '%s\n' "$2" > "${FIXTURES}/$(tr '/?=&' '____' <<< "$1")"; }

# setup <behind_by|-> [comments JSON] [merge token login|-]: one within-policy, all-green Dependabot
# pull request whose head is <behind_by> commits behind main (- for no compare
# response at all; - for a merge token whose /user can't be read).
setup() {
  FIXTURES="$(mktemp -d "${WORK}/case.XXXX")"
  export FIXTURES
  : > "${FIXTURES}/calls"
  fixture "repos/${REPO}/pulls/7" "$(jq -n --arg sha "${SHA}" --arg ref "${BRANCH}" --arg repo "${REPO}" '{
    title: "Bump vite from 6.4.5 to 6.4.6", state: "open", draft: false, mergeable: true,
    user: {login: "dependabot[bot]"}, labels: [],
    head: {sha: $sha, ref: $ref, repo: {full_name: $repo}},
    base: {ref: "main", repo: {default_branch: "main"}}}')"
  fixture "repos/${REPO}/pulls/7/commits" "$(jq -n --arg sha "${SHA}" --arg a "${BOT}" \
    '[{sha: $sha, commit: {author: {email: $a}, committer: {email: "noreply@github.com"}}}]')"
  fixture "repos/${REPO}/commits/${SHA}/check-runs?per_page=100" \
    '{"check_runs": [{"name": "Build", "status": "completed", "conclusion": "success"}]}'
  fixture "repos/${REPO}/rules/branches/main" \
    '[{"type": "required_status_checks", "parameters": {"required_status_checks": [{"context": "Build"}]}}]'
  fixture "repos/${REPO}/commits/${SHA}/status" '{"state": "pending", "total_count": 0}'
  fixture "repos/${REPO}/commits/${SHA}" "$(jq -n --arg m "$(printf 'Bump vite from 6.4.5 to 6.4.6\n\n---\nupdated-dependencies:\n- dependency-name: vite\n  dependency-version: 6.4.6\n  dependency-type: direct:development\n  update-type: version-update:semver-patch\n...\n\nSigned-off-by: dependabot[bot] <support@github.com>')" \
    '{commit: {message: $m, committer: {date: "2026-12-20T10:00:00Z"}}}')"
  if [ "$1" != - ]; then fixture "repos/${REPO}/compare/main...${SHA}" "{\"behind_by\": $1, \"ahead_by\": 1}"; fi
  fixture "repos/${REPO}/issues/7/comments" "${2:-[]}"
  if [ "${3-merge-bot}" != - ]; then fixture user "{\"login\": \"${3-merge-bot}\"}"; fi
}

# check <case> <wanted exit> <wanted merges> <wanted rebase requests> [MERGE_TOKEN]
check() {
  local got=0
  PATH="${WORK}/bin:${PATH}" REPO="${REPO}" GH_TOKEN=read-token PR_NUMBER=7 HEAD_SHA="${SHA}" \
    MERGE_TOKEN="${5-merge-token}" GITHUB_STEP_SUMMARY='' bash "${SCRIPT}" >/dev/null 2>&1 || got=$?
  local merges posts wrong_token
  merges="$(grep -c '^MERGE ' "${FIXTURES}/calls" || true)"
  posts="$(grep -c "^POST .*issues/7/comments" "${FIXTURES}/calls" || true)"
  wrong_token="$(grep -vc 'token=merge-token' "${FIXTURES}/calls" || true)"
  if [ "${got}" -eq "$2" ] && [ "${merges}" -eq "$3" ] && [ "${posts}" -eq "$4" ] && [ "${wrong_token}" -eq 0 ]; then
    echo "ok: $1"
  else
    echo "FAILED: $1 (exit ${got}/$2, merges ${merges}/$3, rebase requests ${posts}/$4, writes without the merge token ${wrong_token})" >&2
    failed=1
  fi
}

setup 0
check 'up to date with main and green merges' 0 1 0

setup 1
check 'one commit behind main is not merged, and Dependabot is asked to rebase' 0 0 1

setup 1 '[{"body": "@dependabot rebase", "created_at": "2026-12-21T09:00:00Z", "user": {"login": "merge-bot"}}]'
check 'behind main with a rebase already asked by the merge token since the head was written asks again for nothing' 0 0 0

setup 1 '[{"body": "@dependabot rebase", "created_at": "2026-12-19T09:00:00Z", "user": {"login": "merge-bot"}}]'
check 'behind main with only a rebase request older than the head asks again' 0 0 1

setup 1 '[{"body": "@dependabot rebase", "created_at": "2026-12-21T09:00:00Z", "user": {"login": "stranger"}}]'
check 'behind main with a rebase request from someone else still asks with the merge token' 0 0 1

setup 1 '[{"body": "@dependabot rebase", "created_at": "2026-12-21T09:00:00Z", "user": {"login": "merge-bot"}}]' -
check 'behind main when the merge token login cannot be read asks again' 0 0 1

setup 3
check 'behind main with no merge token is not merged and asks nothing' 0 0 0 ''

setup -
check 'no answer from the compare API is not merged' 1 0 0

setup '"x"'
check 'a compare answer that is not a count is not merged' 0 0 0

exit "${failed}"
