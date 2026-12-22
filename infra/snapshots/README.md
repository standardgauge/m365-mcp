# Template snapshots

What the templates would deploy, evaluated offline. Each `.bicepparam` file
names a template and a set of options; the `.snapshot.json` beside it is the
output of `bicep snapshot` for it: every resource with its properties
resolved, and every output. No Azure subscription is involved, and the
subscription, resource group and secrets in them are placeholders.

| Parameters | Options |
|---|---|
| `main.default`, `container-app.default` | Every option at its default |
| `main.zone-redundant`, `container-app.zone-redundant` | `zoneRedundant` |
| `main.companion-subnets`, `container-app.companion-subnets` | `zoneRedundant` and `companionSubnets` |
| `main.evaluation-subnet`, `container-app.evaluation-subnet` | `zoneRedundant` and `companionEvaluationSubnet` ([evaluation machine subnet](../../docs/zone-redundancy.md#a-subnet-for-an-evaluation-machine)) |
| `main.sync-copy`, `container-app.sync-copy` | `syncCopy` ([sync-only copy](../../docs/sync-copy.md)) |
| `companion-subnets` | `infra/companion-subnets.bicep` alone, with the values the templates pass it. A template's snapshot does not carry a module's outputs; this one does. |
| `evaluation-subnet` | `infra/evaluation-subnet.bicep` alone, with the values the templates pass it, for its outputs. |
| `key-checks` | `infra/key-checks.bicep`, the functions the templates check application keys with, over fixed cases. Deploys nothing. `bicep snapshot` leaves a `@secure()` parameter unknown, so a template's snapshot can't show a key being refused; `src/__tests__/keyChecks.test.ts` reads these results. |

CI's Template Snapshots job evaluates every parameters file again and fails if
the result differs from its snapshot. A template change that alters what any
of these deploys therefore has to regenerate the snapshots, and the change in
what gets deployed shows in the pull request's diff:

```bash
BICEP=/path/to/bicep bash scripts/bicep-snapshots.sh overwrite   # regenerate
BICEP=/path/to/bicep bash scripts/bicep-snapshots.sh             # check
```

Use the Bicep release CI pins (`BICEP_VERSION` in `.github/workflows/ci.yml`);
another release can evaluate the same template differently. Overwrite mode
also needs `jq`.

`src/__tests__/companionSubnetsInvariant.test.ts` reads the snapshots
([docs/zone-redundancy.md](../../docs/zone-redundancy.md#how-it-is-tested)), and
`scripts/sync-identity-check.js` holds the sync identity off everything but the
sync app in them ([docs/sync-copy.md](../../docs/sync-copy.md#what-keeps-the-two-apart)).
A snapshot is evidence of what the templates ask Azure for, not of what Azure
does with it: a value Azure only knows at deployment, such as an app's
hostname, stays an unevaluated expression.
