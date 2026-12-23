#!/usr/bin/env bash
# dependabot-auto-merge.sh: squash-merge one Dependabot pull request if, and
# only if, every gate below holds. Run by .github/workflows/dependabot-auto-merge.yml;
# docs/dependabot.md describes the rule this enforces.
#
# Gates, in order. Each one that fails prints why and leaves the pull request
# for a person (exit 0), except a failed API call and a missing merge token,
# which fail the run so the Actions tab shows them:
#
#   1. Opened by dependabot[bot], open, not a draft, from a branch of this
#      repository, against the default branch, no `do-not-merge` label.
#   2. Every commit on it is Dependabot's own (its author address, GitHub as
#      committer). A commit a person pushed on top wants a person's review.
#   3. When run from a workflow_run, the pull request's head is still the
#      commit that run tested.
#   4. Every check run on the head completed as success, skipped or neutral,
#      at least one exists, every status check the default branch's rules
#      require is among them as a success, and no commit status is failing.
#      Anything still running means wait: the next workflow to finish runs
#      this again.
#   5. scripts/dependabot-merge-policy.sh says the update is within policy
#      (patch or minor; never a major).
#   6. The head contains the current tip of the base branch (compare
#      behind_by is 0). `main` does not require branches to be up to date, so
#      GitHub calls a stale head mergeable, and green checks on it say nothing
#      about the commit a squash would make on today's `main`. A stale head
#      gets one `@dependabot rebase` comment, made with the merge token, since
#      Dependabot only takes commands from someone with write access; only an
#      earlier request by that same token stops it asking again. The
#      rebase pushes a new head, its checks run, and those runs call this
#      again. Checked last, so `main` has the least time to move before the
#      merge.
#
# The merge goes through DEPENDABOT_MERGE_TOKEN, not the workflow's own token:
# a push made with GITHUB_TOKEN starts no workflows, so CI would never run on
# the merged commit, deploy.yml would never see it, and release-source-check.sh
# would refuse to release it.
#
# Env: GH_TOKEN (reads), MERGE_TOKEN (the merge), REPO (owner/name),
#      PR_NUMBER or HEAD_BRANCH (which pull request), HEAD_SHA (optional, the
#      commit the triggering run tested).
set -euo pipefail

: "${REPO:?}" "${GH_TOKEN:?}"
BOT_LOGIN='dependabot[bot]'
BOT_AUTHOR='49699333+dependabot[bot]@users.noreply.github.com'
BOT_COMMITTER='noreply@github.com'
HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

say() {
  echo "$*"
  if [ -n "${GITHUB_STEP_SUMMARY:-}" ]; then echo "$*" >> "${GITHUB_STEP_SUMMARY}"; fi
}
leave() { say "Left for a person: $*"; exit 0; }

# ── which pull request ───────────────────────────────────────────────────────
if [ -n "${PR_NUMBER:-}" ]; then
  number="${PR_NUMBER}"
else
  : "${HEAD_BRANCH:?PR_NUMBER or HEAD_BRANCH is required}"
  numbers="$(gh api "repos/${REPO}/pulls?state=open&head=${REPO%%/*}:${HEAD_BRANCH}" --jq '.[].number')"
  [ -n "${numbers}" ] || leave "no open pull request for ${HEAD_BRANCH}"
  [ "$(wc -l <<< "${numbers}")" -eq 1 ] || leave "more than one open pull request for ${HEAD_BRANCH}"
  number="${numbers}"
fi

pr="$(gh api "repos/${REPO}/pulls/${number}")"
field() { jq -r "$1" <<< "${pr}"; }
head_sha="$(field .head.sha)"
say "### #${number}: $(field .title)"

# ── 1. the pull request itself ───────────────────────────────────────────────
[ "$(field .user.login)" = "${BOT_LOGIN}" ] || leave "opened by $(field .user.login), not ${BOT_LOGIN}"
[ "$(field .state)" = open ] || leave "state is $(field .state)"
[ "$(field .draft)" = false ] || leave "it is a draft"
[ "$(field .head.repo.full_name)" = "${REPO}" ] || leave "head is in $(field .head.repo.full_name)"
[ "$(field .base.ref)" = "$(field .base.repo.default_branch)" ] || leave "base is $(field .base.ref), not the default branch"
if grep -qxF do-not-merge <<< "$(field '.labels[].name')"; then leave "labelled do-not-merge"; fi
[ "$(field .mergeable)" != false ] || leave "it conflicts with its base; Dependabot rebases it on its own"

# ── 2. nobody else's commits ─────────────────────────────────────────────────
others="$(gh api --paginate "repos/${REPO}/pulls/${number}/commits" \
  --jq ".[] | select((.commit.author.email | ascii_downcase) != \"${BOT_AUTHOR}\"
                     or (.commit.committer.email | ascii_downcase) != \"${BOT_COMMITTER}\") | .sha[0:12]")"
[ -z "${others}" ] || leave "commit(s) not written by Dependabot: $(tr '\n' ' ' <<< "${others}")"

# ── 3. the head the triggering run tested ────────────────────────────────────
if [ -n "${HEAD_SHA:-}" ] && [ "${HEAD_SHA}" != "${head_sha}" ]; then
  leave "head moved from ${HEAD_SHA:0:12} to ${head_sha:0:12}; the newer commit's runs decide"
fi

# ── 4. checks ────────────────────────────────────────────────────────────────
runs="$(gh api --paginate "repos/${REPO}/commits/${head_sha}/check-runs?per_page=100" \
  --jq '.check_runs[] | [.name, .status, (.conclusion // "")] | @tsv')"
[ -n "${runs}" ] || leave "no check runs on ${head_sha:0:12} yet"

pending="$(awk -F'\t' '$2 != "completed" { print $1 }' <<< "${runs}")"
if [ -n "${pending}" ]; then
  say "Waiting on: $(tr '\n' ',' <<< "${pending}" | sed 's/,$//'). The next run to finish checks again."
  exit 0
fi
bad="$(awk -F'\t' '$3 != "success" && $3 != "skipped" && $3 != "neutral" { print $1 " (" $3 ")" }' <<< "${runs}")"
[ -z "${bad}" ] || leave "checks not green: $(tr '\n' ',' <<< "${bad}" | sed 's/,$//')"

required="$(gh api "repos/${REPO}/rules/branches/$(field .base.ref)" \
  --jq '.[] | select(.type == "required_status_checks") | .parameters.required_status_checks[].context')"
while read -r context; do
  [ -n "${context}" ] || continue
  awk -F'\t' -v c="${context}" '$1 == c && $3 == "success" { found = 1 } END { exit !found }' <<< "${runs}" \
    || leave "required check '${context}' has not passed on ${head_sha:0:12}"
done <<< "${required}"

status="$(gh api "repos/${REPO}/commits/${head_sha}/status" --jq '"\(.state) \(.total_count)"')"
case "${status}" in
  *" 0"|success\ *) ;;
  *) leave "commit status is ${status%% *}" ;;
esac

# ── 5. the update itself ─────────────────────────────────────────────────────
commit="$(gh api "repos/${REPO}/commits/${head_sha}")"
message="$(jq -r '.commit.message' <<< "${commit}")"
verdict=0
decision="$(bash "${HERE}/dependabot-merge-policy.sh" "$(field .head.ref)" "$(field .title)" <<< "${message}")" || verdict=$?
say "Policy: ${decision}"
[ "${verdict}" -eq 0 ] || leave "outside the auto-merge policy"

# ── 6. built on the current base ─────────────────────────────────────────────
base_ref="$(field .base.ref)"
behind="$(gh api "repos/${REPO}/compare/${base_ref}...${head_sha}" --jq '.behind_by')"
[[ "${behind}" =~ ^[0-9]+$ ]] || leave "could not tell how far ${head_sha:0:12} is behind ${base_ref} (got '${behind}')"
if [ "${behind}" -ne 0 ]; then
  why="${head_sha:0:12} is ${behind} commit(s) behind ${base_ref}, so its checks did not test what a merge would make"
  [ -n "${MERGE_TOKEN:-}" ] || leave "${why}; DEPENDABOT_MERGE_TOKEN is not set, so nothing can ask Dependabot to rebase"
  # Only a request this token already made counts. Anyone can comment on a
  # public repository, and Dependabot ignores a command from someone without
  # write access, so a stranger's `@dependabot rebase` must not stand in for
  # ours. If the token's own login can't be read (an App token has no /user),
  # nothing counts and it asks again: a repeated request costs a comment.
  asked=0
  me="$(GH_TOKEN="${MERGE_TOKEN}" gh api user --jq .login 2>/dev/null || true)"
  if [ -n "${me}" ]; then
    since="$(jq -r '.commit.committer.date' <<< "${commit}")"
    asked="$(gh api --paginate "repos/${REPO}/issues/${number}/comments" \
      --jq "[.[] | select(.user.login == \"${me}\" and (.body | startswith(\"@dependabot rebase\")) and .created_at >= \"${since}\")] | length" \
      | awk '{ n += $1 } END { print n + 0 }')"
  fi
  if [ "${asked}" -eq 0 ]; then
    GH_TOKEN="${MERGE_TOKEN}" gh api -X POST "repos/${REPO}/issues/${number}/comments" \
      -f body='@dependabot rebase' >/dev/null
    say "Asked Dependabot to rebase #${number} onto ${base_ref}."
  fi
  say "Waiting: ${why}. The rebased head's runs check again."
  exit 0
fi

# ── merge ────────────────────────────────────────────────────────────────────
if [ -z "${MERGE_TOKEN:-}" ]; then
  say "Within policy, but DEPENDABOT_MERGE_TOKEN is not set, so nothing can merge it. See docs/dependabot.md."
  echo "::error::DEPENDABOT_MERGE_TOKEN is not set; #${number} is within policy and was not merged."
  exit 1
fi

GH_TOKEN="${MERGE_TOKEN}" gh pr merge "${number}" --repo "${REPO}" --squash --match-head-commit "${head_sha}"
say "Merged #${number} at ${head_sha:0:12}."
