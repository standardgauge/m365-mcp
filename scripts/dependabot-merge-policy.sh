#!/usr/bin/env bash
# dependabot-merge-policy.sh: decide whether a Dependabot pull request is one
# the auto-merge workflow may land without a person reading it.
#
# Reads the Dependabot commit message on stdin and takes the pull request's
# head branch and title as arguments. Dependabot writes an `updated-dependencies`
# block into every commit message with one entry per dependency it moved, and
# each entry's `update-type` says how far the version moved. The rule, by the
# ecosystem the branch name says Dependabot was watching:
#
#   npm             every entry a semver patch or minor
#   github_actions  every entry a semver patch or minor
#   docker          every entry a semver patch, or a digest-only bump (the
#                   same tag rebuilt: no update-type, and a title that moves
#                   from one digest to another)
#
# Anything else is held for a person: a major bump, an entry with no
# update-type outside the docker digest case, a branch from an ecosystem not
# listed, or a message with no metadata block at all. docs/dependabot.md has
# the reasoning behind each line.
#
# Usage: scripts/dependabot-merge-policy.sh <head-branch> <title> < message
# Prints one line saying why. Exit 0 merge, 1 hold, 2 bad usage.
set -euo pipefail

if [ "$#" -ne 2 ]; then
  echo "usage: dependabot-merge-policy.sh <head-branch> <title> < message" >&2
  exit 2
fi

BRANCH="$1"
TITLE="$2"
MESSAGE="$(cat)"

hold() { echo "hold: $*"; exit 1; }

case "${BRANCH}" in
  dependabot/npm_and_yarn/*) ecosystem=npm ;;
  dependabot/github_actions/*) ecosystem=github_actions ;;
  dependabot/docker/*) ecosystem=docker ;;
  *) hold "branch ${BRANCH} is not from an ecosystem this policy covers" ;;
esac

# The metadata block runs from `updated-dependencies:` to the `...` that closes
# it. Split it into one line per entry, `<name>\t<update-type or empty>`.
entries="$(
  awk '
    /^updated-dependencies:[[:space:]]*$/ { inblock = 1; next }
    inblock && /^\.\.\.[[:space:]]*$/ { if (name != "") print name "\t" type; done = 1; exit }
    inblock && /^- dependency-name:/ {
      if (name != "") print name "\t" type
      name = $0; sub(/^- dependency-name:[[:space:]]*/, "", name); gsub(/"/, "", name)
      type = ""
      next
    }
    inblock && /^[[:space:]]+update-type:/ {
      type = $0; sub(/^[[:space:]]+update-type:[[:space:]]*/, "", type)
    }
    END { if (!done) exit 3 }
  ' <<< "${MESSAGE}"
)" || hold "no complete updated-dependencies block in the commit message"

[ -n "${entries}" ] || hold "the updated-dependencies block names no dependency"

# shellcheck disable=SC2016 # the backticks are literal, as Dependabot writes them
digest_title='^Bump [^ ]+ from `[0-9a-f]+` to `[0-9a-f]+`$'
count=0
while IFS=$'\t' read -r name type; do
  count=$((count + 1))
  case "${ecosystem}:${type}" in
    npm:version-update:semver-patch|npm:version-update:semver-minor) ;;
    github_actions:version-update:semver-patch|github_actions:version-update:semver-minor) ;;
    docker:version-update:semver-patch) ;;
    docker:)
      [[ "${TITLE}" =~ ${digest_title} ]] \
        || hold "${name} has no update-type and the title is not a digest bump"
      ;;
    *) hold "${name} is ${type:-an update with no update-type} (${ecosystem})" ;;
  esac
done <<< "${entries}"

echo "merge: ${count} ${ecosystem} update(s) within the policy"
