#!/usr/bin/env bash
# bicep-snapshots.sh: evaluate the templates offline and compare what they would
# deploy against the snapshots committed under infra/snapshots/.
#
# Each infra/snapshots/*.bicepparam names a template and a set of options.
# `bicep snapshot` evaluates it without Azure: every resource the deployment
# would create, with its properties resolved, and every output. The snapshot
# sits beside the parameters file as <name>.snapshot.json. CI runs this in
# validate mode, so a template change that alters what any option deploys
# fails until its snapshot is regenerated, and the change shows in the diff.
# src/__tests__/companionSubnetsInvariant.test.ts and scripts/sync-identity-check.js
# read the snapshots.
#
# Usage: scripts/bicep-snapshots.sh [validate|overwrite]   (default: validate)
# BICEP names the binary (default: bicep on PATH). CI pins the version; a
# different version can evaluate differently, so regenerate with the same one.
# Overwrite mode also needs jq.
set -euo pipefail

MODE="${1:-validate}"
BICEP="${BICEP:-bicep}"
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"

# Placeholder scope. Names derived from it (uniqueString) are stable, and none
# of it is a real subscription.
SCOPE=(--subscription-id 00000000-0000-0000-0000-000000000000
       --resource-group rg-example --location westus3
       --deployment-name snapshot)

status=0
for params in "${ROOT}"/infra/snapshots/*.bicepparam; do
  echo "bicep-snapshots: ${MODE} $(basename "${params}")"
  "${BICEP}" snapshot "${params}" --mode "${MODE}" "${SCOPE[@]}" || status=1
  # Bicep writes outputs in no fixed order. Sort the keys so a regenerated
  # snapshot differs from the old one only where the deployment does;
  # validation compares by value, so the order never fails it.
  if [ "${MODE}" = overwrite ]; then
    snapshot="${params%.bicepparam}.snapshot.json"
    jq -S . "${snapshot}" > "${snapshot}.tmp" && mv "${snapshot}.tmp" "${snapshot}"
  fi
done
exit "${status}"
