# The sync-only copy

The same image can run a second time as a copy that answers nobody. It exists
for work that has to read Microsoft 365 without a person present, such as
keeping an outside index current ([retrieval hooks](retrieval-hooks.md)). That
work may one day need an identity of its own, and that identity must never sit
on anything that answers people. So it gets an app of its own, with no
address, no tools and no sign-in, and the answering app never carries its
identity.

It is off by default. A deployment that doesn't turn it on is unchanged: same
routes, same tools, same template output.

This page covers the mode, the deployment and the checks. What the sync copy
reads is on two other pages: people's mail through [index
grants](index-grants.md), and shared sites an administrator picks, through
this identity, with [chosen sites](index-sites.md). Both are off by default.

## What runs in sync mode

`MCP_RUN_MODE` picks the mode when the container starts:

| Value | Mode |
|---|---|
| unset, empty or `answer` | The answering copy, as every deployment has always run. |
| `sync` | The sync copy. It also needs `MCP_INDEX_GRANTS_ENABLED=true`, which the template sets; without it the container exits before the Functions host starts. |
| anything else | Refused. The container exits before the Functions host starts. |

An unknown value is refused, not defaulted. A typo in the sync app's setting
must not start a full answering copy next to the sync identity.

In sync mode the Functions host registers `GET /health` and nothing else. The
MCP endpoint, every tool, every REST route, the admin console, sign-in, the
install routes and the extension update routes are never registered, so they
return the host's 404. The modules behind them aren't loaded either. The
loader is `src/startup/functions.ts`. The worker's entry point used to be a
glob over every file in `dist/functions/`; now it is `dist/startup/main.js`,
which loads that same set in the answering copy and only `health` in the sync
copy.

The sync copy doesn't need `MCP_SESSION_HMAC_KEY` or `MCP_DATA_ENCRYPTION_KEY`,
since nothing in it uses them, and it must never have them: they decrypt
people's sessions, and the sync copy reads mail through [index
grants](index-grants.md) instead, under a key of their own. The template
doesn't give it them, the template check fails if it names either, and the
grant functions refuse to run in a process that holds one.

`/` is the one path the Functions host answers by itself. In the answering copy
the console route claims it. In the sync copy nothing does, so the host would
serve its own landing page there. The template sets
`AzureWebJobsDisableHomepage=true`, and the host then answers `/` with an
empty 204 and runs no function. The host's own key-protected admin paths
exist in every Functions host, in both copies, and aren't routes of this
server.

## Deploying it

Both `infra/main.bicep` and `infra/container-app.bicep` take a `syncCopy`
parameter, `false` by default. With it set to `true` they also deploy
`infra/sync-copy.bicep`:

- A Container App named `<containerAppName>-sync`, in the same environment,
  running the same image repository and tag with `MCP_RUN_MODE=sync`.
- **No ingress.** The app has no address, public or internal. The probes in
  `infra/probes.json` reach `/health` on the container port directly.
- **One replica**, always running.
- **No secrets.** No client secret, no application keys, no storage account,
  no Key Vault reference.
- **Two identities:** the image-pull identity the answering app already uses,
  which holds only `AcrPull` on the registry, and a new user-assigned identity,
  `<appName>-sync`, that belongs to this app alone.

The template grants the sync identity nothing. Any permission it later gets is
granted by an administrator, outside the templates: for [chosen
sites](index-sites.md), Graph's `Sites.Selected` and the read role on each
picked site, with the [site identity script](site-identity-script.md). To find
its principal:

```bash
az identity show --resource-group <rg> --name <appName>-sync --query principalId -o tsv
```

The deploy workflow updates images and never applies Bicep, so an existing
install turns the copy on by applying its template once with
`syncCopy=true`. To roll the sync copy forward with each deploy after that,
set the repository variable `SYNC_COPY_APP_NAME` to its app name. The deploy
then moves it to the same image once the answering app has passed its smoke,
and waits until its new revision reports healthy. With the variable unset,
the deploy doesn't touch it.

It costs one always-on replica at 0.5 vCPU and 1 GiB.

## What keeps the two apart

| Holds | Where |
|---|---|
| The sync copy registers only `GET /health`. Every route the answering copy registers is absent from it, and no MCP, tool, sign-in or console module loads. | `src/__tests__/syncCopyRoutes.test.ts`, which loads the real function files through the real loader in both modes |
| The image as built answers `/health` in sync mode with no keys and returns 404 on the MCP endpoint, sign-in, the console, the installer and the REST routes that answer in the answering container. `/` gets the host's empty 204. An unknown mode stops the container. | CI, *Container Boot*, step *Sync copy serves /health and nothing else* |
| The sync identity is declared in `infra/sync-copy.bicep` and nowhere else, and no other template reads it back from the module. | `scripts/sync-identity-check.js`, run in CI as *Sync identity stays off the answering app* |
| The answering app carries only its image-pull, runtime and system-assigned identities, and names no other identity on a registry or a Key Vault reference. | the same check |
| Those identities are what their names say. Each symbol the answering app names (`acrPullIdentity`, `runtimeIdentity`) must resolve, in the same template, to one unconditional user-assigned identity declared there and named exactly `'${appName}-acr-pull'` or `'${appName}-runtime'`; the sync module's `syncIdentity` must be named exactly `'${appName}-sync'`. The suffixes differ, so no value of `appName` makes an answering identity the sync identity. A conditional, looped, `existing` or renamed declaration fails. | the same check |
| The identity sets are exact, not just allowed: the answering app carries both of its user-assigned identities and the sync app carries both the image-pull identity and its own, each once. Every template deploying the module passes it `acrPullIdentity.id` as the image-pull identity. | the same check |
| No template outside the sync module grants or declares a Microsoft Graph application permission (a Graph Bicep resource, an app role assignment, required resource access, Graph's app id), and no template runs a deployment script. In the sync module a Graph resource is allowed only if it is granted to the sync identity. | the same check |
| The check covers everything the templates deploy. It reads every `.bicep` file under `infra/`, at any depth, and fails on a module that isn't one of them (a registry, template-spec, JSON or out-of-tree module), on a `Microsoft.Resources` nested deployment, template spec or deployment stack, on an import from outside them, and on any Bicep extension outside the sync module. A grant passed down a module chain lands in a file it checks. Resource types are matched in any case, as Bicep matches them, so `microsoft.resources/deployments` or `microsoft.app/containerapps` is held to the same rules. | the same check |
| The sync app has no ingress and no secrets, names neither session store key (`MCP_SESSION_HMAC_KEY`, `MCP_DATA_ENCRYPTION_KEY`), sets `MCP_RUN_MODE=sync` and turns the host's landing page off. It is deployed only behind `syncCopy`, which defaults to `false`. | the same check |
| The same holds in what the templates evaluate to, not only in how they're written. `infra/snapshots/` has `main` and `container-app` evaluated offline by `bicep snapshot` with every option at its default and with `syncCopy` on. Turning `syncCopy` on must add exactly the sync app and its own identity and leave every other resource unchanged, and the sync identity's resource id must appear in no other resource: nothing else carries it, grants to it or reads it. No snapshot may hold a Graph or `Microsoft.Resources` resource or an app role assignment. Bicep has already resolved every symbol, condition, module and `resourceId()` there, and types, keys and ids are compared without regard to case, so this half doesn't depend on reading Bicep source correctly. | the same check, on `infra/snapshots/*.snapshot.json`; CI's *Template Snapshots* job fails when a template no longer evaluates to its committed snapshot |

`src/__tests__/syncIdentityCheck.test.ts` runs the check against copies of the
templates and snapshots broken in each of those ways, so a check that had
stopped failing would show up there.

Why both halves: the source check reads Bicep text, so each way of writing the
same deployment that it doesn't know about is a way past it. Review found three
(a symbol renamed by a condition, a grant in a nested module, a resource type
written in lower case). The source check now handles each, and the snapshot
half closes the class, because Bicep does the reading there. A template change
that alters what `syncCopy` deploys has to regenerate the snapshots
(`infra/snapshots/README.md`), and the change in what gets deployed shows in the
pull request's diff.

The check reads the templates in this repository. It can't see a change made
outside them: someone with rights on the resource group can still attach the
sync identity to the answering app in the portal. See the
[threat model](threat-model.md#16-the-sync-only-copy), row 16.1.
