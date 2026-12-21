# The site identity script

`scripts/site-identity.js` grants and removes the sync copy's read access to
one site, and audits everything the identity holds against the sites that
were picked ([chosen sites](index-sites.md)). An administrator runs it with
their own sign-in.

It exists because the sync copy can't prove its own reach. Site grants are
kept on the sites, not in the identity's token, and Microsoft says not to rely
on what that token contains. So the check runs outside the sync copy, as a
person, and asks Graph and Exchange directly.

## What you need

- Node 22 and a clone of this repository.
- A Graph token from your own sign-in, with `Sites.FullControl.All`,
  `Application.Read.All` and `DelegatedPermissionGrant.Read.All`. For
  `assign-role`, also `AppRoleAssignment.ReadWrite.All`. Granting an
  application permission on Microsoft Graph takes a Privileged Role
  Administrator or a Global Administrator; granting a site takes a SharePoint
  Administrator or a Global Administrator.
- For the audit, Exchange Online PowerShell, as an Exchange administrator.
- The identity's client id, and the grant registration's client id if the
  deployment indexes mail.

One way to get the token, with Microsoft Graph PowerShell:

```powershell
Connect-MgGraph -Scopes 'Sites.FullControl.All','Application.Read.All','DelegatedPermissionGrant.Read.All','AppRoleAssignment.ReadWrite.All'
$r = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me' -OutputType HttpResponseMessage
$env:M365_ADMIN_GRAPH_TOKEN = $r.RequestMessage.Headers.Authorization.Parameter
```

The script reads the token from `M365_ADMIN_GRAPH_TOKEN` and nowhere else,
sends it only to `graph.microsoft.com`, and never prints it. Clear the variable
when you're done. It lasts about an hour.

## The chosen list

`grant` and `audit` compare against the sites picked in the console. Pass them
as `--chosen <file>`, where the file is the JSON the
[search index console](index-console.md)'s administrator view returns
(`GET /api/manage/index/admin`, signed in to the console as a Global
Administrator), or its `sites` array on its own. Save it as it comes.

Every row carries `expiresAt`, when the pick's lifetime runs out (`null` for
always). A pick past its `expiresAt` counts as not chosen: `grant` refuses it,
and the audit reports a grant still on it as an extra site. So the file must
keep that field. A list of bare site ids, or a row without `expiresAt`, is
refused, because it can't say a pick has expired, and an expired site's grant
would pass the audit.

## Commands

All of them take `--identity <client id>`.

| Command | What it does |
|---|---|
| `assign-role` | Gives the identity Graph's `Sites.Selected`. If it already has it, takes it off and puts it back, which is the test event for the Entra alert rule. Removing it for that moment doesn't remove any site grant. |
| `grant --site <id> --chosen <file>` | Grants the read role on one site. Refused, before any request, if the site isn't on the chosen list or its pick has expired. Counts as already granted only when the identity holds exactly one permission there and it is `read` alone. Refused if the identity holds any other role there, including a `read` beside a `write` or wider grant; remove those first. |
| `remove --site <id>` | Removes every permission the identity holds on one site, and nothing anyone else holds. |
| `remove-all` | Removes the identity's permissions from every site your sign-in can list. For incident response. Lists any site it couldn't check. |
| `audit --chosen <file> --exchange <file> [--grant-registration <client id>]` | Reads and compares. Writes nothing. |

```bash
node scripts/site-identity.js grant --identity <client id> --site <site id> --chosen chosen.json
```

## The audit

```bash
node scripts/site-identity.js audit --identity <client id> --chosen chosen.json \
  --exchange exchange.json --grant-registration <grant registration client id>
```

It checks, and prints `FAIL` with a line for each difference:

- **The identity's Graph permissions.** It must hold `Sites.Selected` and
  nothing else: any other app role, on Graph or any other API, is an extra
  permission. Any delegated grant on it is extra too.
- **Every site's grants.** For each site your sign-in can list, plus every
  picked site, every permission naming the identity. A picked site must be
  granted read and nothing more. Any other site granted to it is an extra
  site, which includes a site taken off the chosen list, or whose pick has
  expired, whose grant is still there.
- **The grant registration,** when you pass it. No app role at all, and
  delegated grants on Microsoft Graph only, for `Mail.Read` and the sign-in
  scopes (`openid`, `profile`, `email`, `offline_access`).
- **Exchange.** No Exchange service principal and no management role
  assignment for either app. The sync copy needs none to read sites, so any is
  an over-grant, whatever its scope.
- **Anything it couldn't check.** A site whose grants it couldn't read, or a
  missing, stale or incomplete Exchange inventory, fails the audit. An audit
  that couldn't look doesn't pass.
- **Every page.** Graph answers a list in pages, and the script follows each
  page's next link until a page comes without one. A page with no list of
  records, a next link that is present but empty or isn't a Graph v1.0 URL, a
  next link that leaves the list or comes back to a page already read, or a
  list still paging after 1,000 pages is an incomplete read, not a short one.
  On the site list or the identity's permissions the audit stops
  without passing and `remove-all` stops without saying `done`; on one site's
  grants that site fails the audit, and `remove-all` names it as one to check
  by hand.

It exits 0 when everything matches, 1 on any difference, and 2 when it
couldn't run.

The site list comes from Graph's site search, so it covers the sites your
sign-in can find. A SharePoint Administrator finds every site, but search can
lag a site created in the last few hours. The tripwire and the alerts cover the
gap; run the audit again the next day if a site was just created.

### The Exchange inventory

Exchange's service principals and role assignments aren't in Graph. Write them
to a file with Exchange Online PowerShell, then pass it as `--exchange`:

```powershell
Connect-ExchangeOnline
$apps = @('<identity client id>', '<grant registration client id>')
$sps = @(Get-ServicePrincipal | Where-Object { $apps -contains $_.AppId })
$ras = @(foreach ($sp in $sps) { Get-ManagementRoleAssignment -RoleAssignee $sp.ObjectId })
[ordered]@{
  generatedAt = (Get-Date).ToUniversalTime().ToString('o')
  checkedAppIds = $apps
  servicePrincipals = @($sps | Select-Object AppId, ObjectId, DisplayName)
  roleAssignments = @($ras | Select-Object Name, Role, RoleAssigneeName, CustomResourceScope)
} | ConvertTo-Json -Depth 4 | Set-Content exchange.json
```

The audit refuses a file more than a day old, or one whose `checkedAppIds`
doesn't name every app it audits. It also refuses a file that is missing
`servicePrincipals` or `roleAssignments`, or has either one as anything but a
list of records (an `AppId` on each service principal, a `Role` on each
assignment): a missing list means the inventory didn't look, not that Exchange
holds nothing. Keep the `@(...)` wrappers in the step above, so an empty result
is written as `[]` rather than `null`.

## When to run it

- Whenever a site is picked or removed: `grant` or `remove`, then `audit`.
- Before go-live.
- Every month, with the alert test events below.

## The alert test events

The sync copy won't run until each permission alert rule has fired in the last
30 days ([chosen sites](index-sites.md#4-the-permission-alerts)). Fire both
with each monthly audit:

- **Entra:** `node scripts/site-identity.js assign-role --identity <client id>`.
- **Exchange:** register and remove an Exchange service principal for the
  identity, which grants nothing:

  ```powershell
  New-ServicePrincipal -AppId '<identity client id>' -ObjectId '<identity object id>' -DisplayName 'alert test'
  Remove-ServicePrincipal -Identity '<identity object id>' -Confirm:$false
  ```

Wait for both alerts to arrive, then run the audit, which must show no Exchange
service principal.

## Limits

The script has run only against a fake Graph in the tests
(`src/__tests__/siteIdentityScript.test.ts`). The Graph calls are the
documented ones for site permissions, app role assignments and delegated
grants, but prove them on a real tenant before relying on the audit.
