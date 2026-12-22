# M365 MCP Server — Operations Runbook

**Audience:** Operators managing a live M365 MCP Container App. The worked
example throughout is the `your-mcp-host.example.com` instance; every command takes
the same shape for any tenant with the resource names swapped. \
**Last updated:** October 2026


Standing a tenant up from nothing is the [customer go-live
checklist](customer-go-live.md); its Entra items draw on
[`entra-setup.md`](entra-setup.md).

* * *

## Service overview

Property| Value \
---|--- \
Live URL| https://your-mcp-host.example.com \
MCP endpoint| https://your-mcp-host.example.com/api/mcp \
Admin UI| https://your-mcp-host.example.com/ (site root — see Reserved paths) \
Container App| m365-mcp (rg-m365-mcp, Azure East US) \
ACR| somamcpacr.azurecr.io \
Storage Account| stm365mcp \
Settings snapshots| stm365mcpbak, container settings-snapshots ([settings backup](#settings-backup)) \
Entra app| your M365 MCP app registration (app ID from the Entra portal) \
Repo (deploy fork)| your-org/your-deploy-fork \
CI/CD| GitHub Actions — the deploy workflow (push to main) \

* * *

## Reserved paths

The Azure Functions host claims some URL paths for itself before any of our
functions see the request. Do not point user-facing config at them.

Path| Owner| Behaviour \
---|---|--- \
`/admin/*`| Functions host admin API| 401 with `WWW-Authenticate: Bearer`, or an empty 404. Master-key protected. \
`/runtime/*`| Functions host| Reserved by the runtime. \

`serveAdmin` is registered as a catch-all (`{*restOfPath}`) and serves the admin
SPA from the **site root**, with SPA fallback for any unmatched path. It would
happily serve `/admin` too, but the host intercepts that path first, so the
request never arrives.

Two consequences worth remembering:

  * The admin UI URL is the bare origin, e.g. `https://your-mcp-host.example.com/`. There is no `/admin` route and there cannot be one.
  * `FRONTEND_URL` / the `frontend-url` secret must be the origin. Setting it to `<host>/admin` ends every login on an empty 404 — which is exactly what shipped on all three tenants until. The Bicep templates still write that value on a fresh provision; set the secret to the root right after deploying them.

To tell an app-served 404 from a host-served one: every response from our code
carries the security headers (`content-security-policy`, `strict-transport-security`).
A bare 404 with `content-length: 0` and none of those headers came from the host.

* * *

## Admin API sessions

The admin API, `/api/manage/*`, does not accept the session token an MCP client
uses. A request must come from the admin UI in a browser, and carry both:

  * the `mcp_session` cookie, and
  * the `mcp_console` cookie, which only an interactive sign-in at `/api/auth/login` sets. It is HttpOnly, `SameSite=Strict`, scoped to `/api`, and bound by MAC to that exact `mcp_session` value.

It must also pass an Origin check: the `Origin` header, when present, must be
the instance's own origin (or `FRONTEND_URL`'s, for local development), and
`Sec-Fetch-Site` must be `same-origin`. A typed or bookmarked GET (`none`) is
allowed, so an admin can open an `/api/manage/...` URL in the signed-in browser.
A bearer token, `x-session-token`, or a copied `mcp_session` cookie gets a 401.

The session behind the cookie must also be a browser session. The installers
and the desktop extension get a separate client session of their own at
install-confirm, never the browser's token, so a client's token is no part of
an admin credential. A session from before session kinds were recorded counts
as neither: the first admin visit after upgrading sends the user through sign-in
once.

The same Origin check guards the `mcp_session` cookie everywhere else. On
`/api/mail/settings`, the REST tool routes, `/api/mcp` and `/api/auth/refresh`
the cookie authenticates only a request from the instance's own pages; a
request from another origin, a sibling subdomain included, is treated as if it
carried no cookie and gets a 401. Bearer and `x-session-token` callers are
unaffected.

The console session lasts 30 minutes idle and never more than 8 hours from the
sign-in that started it. The admin UI renews it through `/api/auth/me` every
five minutes while its tab is visible, and sends the user back through sign-in
once it has lapsed; with a live Microsoft session that is a redirect, not a
prompt. Logout is a `POST` to `/api/auth/logout` and also checks Origin. It
ends the console session along with every session row for the user.

Nothing is stored for it: the cookie is checked against `MCP_SESSION_HMAC_KEY`,
so rotating that key ends every console session along with every other session.
Code: `src/services/consoleSession.ts`. Threat model: [section 7](threat-model.md#7-admin-surface).

* * *

## Monitoring

### Azure Monitor — Container App metrics

Portal path: **rg-m365-mcp → m365-mcp → Metrics**

  * **Requests** — request volume and HTTP status code distribution. Spike in 5xx indicates an application error.
  * **CPU utilization** and **Memory utilization** — normal idle: <10% CPU, <300 MiB. Sustained >80% CPU warrants investigation or scale-up.
  * **Replica count** — at rest it equals the app's minimum replicas, 1 by default or 2 on an instance that keeps a second replica running ([Scaling](#scaling)). It rises to at most 3 under load (20 concurrent requests per replica). A count below the minimum means a replica crashed and its replacement has not started yet.
  * **Response latency** — P99 above 5 seconds during non-heavy-Graph calls indicates a problem.



### Health probe

The endpoint is `/health`, not `/api/health`. Check the body, not just the exit
code — `curl -f` alone is not a health check here.

```
# Quick health check from any machine
curl -fsS https://your-mcp-host.example.com/health | jq -e '.status == "ok"' >/dev/null \
  && echo "OK" || echo "FAIL"
# Expected: HTTP 200, application/json, {"status":"ok","sha":"<deployed commit>"}
```

Why the body assertion: until this runbook said `curl -f .../api/health`.
That route has never existed. The admin SPA is served by a catch-all that fell
back to `index.html` for any unmatched path, so the probe received 200
`text/html`, `curl -f` succeeded, and the documented check reported OK for
months — it could not have failed even with the API completely dead. Unmatched
`/api/*` now returns a real 404, but the habit is the point: assert on content.

`.sha` is the deployed commit, so the same call answers "is it up" and "is it
running what I think it is".

There is no external probe unless you add one. Run these same conditions from it.

### Session table check
```
# Count active sessions in Azure Table Storage
az storage entity query \
  --account-name stm365mcp \
  --table-name mcpSessions \
  --auth-mode login \
  --query "items | length(@)"
```

### GitHub Actions deploy status
```
gh run list -R your-org/your-deploy-fork --workflow the deploy workflow --limit 5
```

### Index sync loop

Only where the sync copy runs the [index sync loop](index-sync.md). Alert on
both lines from the sync app:

```
ContainerAppConsoleLogs_CL
| where Log_s has "ALERT index full resync held" or Log_s has "ALERT index sync loop not started"
```

A held folder waits for an operator to delete its row in `IndexSyncResyncCap`
([the full-resync cap](index-sync.md#the-full-resync-cap)). A loop that didn't
start is turned on but couldn't confirm the index writer's address is private;
it tries again every minute. To stop the loop for the whole firm, set the
switch ([the firm-wide off switch](index-sync.md#the-firm-wide-off-switch)).

* * *

## Log access

### Live logs (streaming)
```
# Stream logs from the active revision
az containerapp logs show \
  --name m365-mcp \
  --resource-group rg-m365-mcp \
  --follow

# Show the last 100 log lines without streaming
az containerapp logs show \
  --name m365-mcp \
  --resource-group rg-m365-mcp \
  --tail 100
```

### Logs via Azure portal

Portal path: **rg-m365-mcp → m365-mcp → Logs (Log Analytics)**

Useful queries:
```
// Recent errors
ContainerAppConsoleLogs_CL
| where ContainerAppName_s == "m365-mcp"
| where Log_s contains "ERROR" or Log_s contains "error"
| order by TimeGenerated desc
| take 50

// All logs from the last hour
ContainerAppConsoleLogs_CL
| where ContainerAppName_s == "m365-mcp"
| where TimeGenerated > ago(1h)
| order by TimeGenerated desc
```

### Host health-check noise

The Container App runs without `AzureWebJobsStorage` by design (see
`infra/container-app.bicep`). The Functions host still registers its own
storage health check and cannot be told not to, so that check reports
`azure.functions.webjobs.storage Unhealthy: Unable to create client for
AzureWebJobsStorage` on every 30-second publish. The service is unaffected:
the probes check the app's own `/health`, not the host's health report.

Left alone, the host's health-check publisher writes that report to the
console on every publish as a `warn:` entry, a header line naming the
category followed by `Process reporting unhealthy: Unhealthy. Health check
entries are {...}`. Any console-log alert keyed on warnings then fires
constantly and real warnings drown. `host.json` sets that category,
`Microsoft.Azure.WebJobs.Script.Diagnostics.HealthChecks.TelemetryHealthCheckPublisher`,
to `Error`, which drops the entry. The cost is that the host's own lifecycle
health reports are not logged either; the probes and `/health` cover the same
ground. The container boot test in CI fails if the entry comes back.

If an instance still shows it, for example after a host update moves the
publisher to another category, exclude it from the query rather than
loosening the alert. The console writes the header and the body as separate
rows, so drop both:

```
ContainerAppConsoleLogs_CL
| where ContainerAppName_s == "m365-mcp"
| where Log_s !has "TelemetryHealthCheckPublisher"
| where Log_s !has "azure.functions.webjobs.storage"
| where Log_s has "warn" or Log_s contains "error"
| order by TimeGenerated desc
| take 50
```

### Application audit log

Every allowed and denied call on both the REST and MCP surfaces, every
authentication event and every admin policy change is written to two places. The **authoritative record** is the `M365McpAudit_CL` table in the
instance's Log Analytics workspace (next section), which is where a security
team or SIEM should read it. A working copy goes to the `auditLog` table in the
tenant's storage account: tenant, user, device label, operation, resource,
result, reason, source, client IP, before, after, timestamp. That copy backs the admin screen;
a Global Administrator reads it in the admin UI (Audit Log), which also exports
the filtered view as CSV. The same endpoint answers a URL typed into the address
bar of the browser that is signed in to the admin UI:

```
# JSON, newest first, filters are optional
https://your-mcp-host.example.com/api/manage/audit-log?result=denied&limit=500
# CSV
https://your-mcp-host.example.com/api/manage/audit-log?format=csv
```

`/api/manage/*` accepts only the admin UI's browser session, never the session
token an MCP client holds, so `curl` with a bearer token or a copied
`mcp_session` cookie gets a 401. See [Admin API sessions](#admin-api-sessions).

Events that are not tool calls:

| Operation | Written when | Actor and target |
|---|---|---|
| `auth.login` | Browser sign-in completes (`resource` `browser` or `install`), or fails: identity-platform error, state mismatch, missing PKCE verifier or nonce, missing code, foreign tenant (`resource` `tenant:<id>`), callback error | The signed-in user; on failure no user, in the instance's own tenant |
| `auth.device_login` | A device-code sign-in completes or fails | As above. The address is the one that started the flow |
| `auth.install_handoff` | The browser enters the installer's code on install-confirm and a new client session is minted and attached (`resource` `attach`; denied if the callback could not record the pending handoff, the client session could not be created, or the attach failed), the user declines it or it is discarded after five wrong codes (`confirm`, denied), the installer collects it (`poll`), or polls an expired nonce (`poll`, denied) | The signed-in user. Compare the two addresses: `attach` and `confirm` are the browser, `poll` is the machine running the installer |
| `auth.logout` | A logout ended a session, or failed to | The user whose sessions were deleted |
| `auth.refresh`, `auth.session_renew` | `/api/auth/refresh`, or a request on a session idle past its TTL, renews it or fails to | The session's user |
| `policy.deny_list.global.add` / `.remove` | A global deny entry changes | The admin; `resource` is `<type>:<path>` |
| `policy.deny_list.user.add` / `.remove` / `.clear` | A per-user deny list changes | The caller; `resource` is `user:<id>/<type>:<path>` or `user:<id>` |
| `policy.services.set`, `policy.read_only.set`, `policy.allowed_sites.set` | Tenant service settings change | The admin; `resource` `tenant` |
| `policy.user_services.set`, `policy.mail_config.set` | A user's service overrides or mail config change | The caller; `resource` `user:<id>` |
| `set_email_output_policy`, `set_email_output_mode` | Draft-mode policy, or a user's own output mode, changes | The caller; `resource` `tenant`, `user:<id>` or the user id |
| `set_outbound_policy` | The outbound policy for calendar invitations, response comments or Teams sends changes | The admin; `resource` `tenant` or `user:<id>`; `reason` lists the channels set |
| `admin.*.read` | Refusals only: a non-admin asked for the audit log, sessions, tenant users, mail config, draft-mode policy, outbound policy, or another user's deny list or overrides | The caller |

Every policy operation is also written, `denied` with reason `Global
Administrator role required`, when a caller fails the admin check. `before` and
`after` hold the value as JSON, capped at 8,000 characters each.

The client IP is the entry the Container Apps ingress appended to
`X-Forwarded-For`, never one the client sent, with any port removed and IPv6
addresses kept whole. Behind Front Door or an Application Gateway set
`RATE_LIMIT_TRUSTED_PROXY_HOPS=2` (see [Rate limiting](#rate-limiting-and-ingress-restriction)),
or every row records the proxy's address. Rows written before this change may
hold the whole forwarded header (REST) or nothing (MCP).

#### Audit log retention

Rows older than `AUDIT_LOG_RETENTION_DAYS` (default **365**) are deleted
automatically. The purge runs at most once a day per replica, started by the
first audited call after the last run, so it runs whenever the server is in use.
It is not a Functions timer trigger: those need `AzureWebJobsStorage`, which the
Container App runs without. Every run logs one line, including runs that delete
nothing, so you can confirm it is alive:

```
ContainerAppConsoleLogs_CL
| where ContainerAppName_s == "m365-mcp"
| where Log_s contains "Retention purge"
| order by TimeGenerated desc
| take 10
```

No line in the last two days on a server that is taking calls means the purge
has stopped. A `Retention purge failed` line carries the storage error.

To change the window, or set `0` to keep every row:

```
az containerapp update -n m365-mcp -g rg-m365-mcp --set-env-vars AUDIT_LOG_RETENTION_DAYS=730
```

An invalid value (negative, fractional, not a number) logs an error and falls
back to 365. It never turns retention off; only an explicit `0` does.

Before shortening the window, or when a client asks for a record the window
would drop, export first. The export is the archive; the purge does not keep a
copy:

```
# Everything older than the new cutoff, as CSV, from the signed-in browser
https://your-mcp-host.example.com/api/manage/audit-log?endDate=2026-01-01T00:00:00Z&limit=1000&format=csv
```

The endpoint returns at most 1000 rows per call, newest first. For a larger
range, page backwards by setting `endDate` to the oldest `timestamp` in the
previous file until a call returns no rows.

#### Log Analytics retention

Container console logs and telemetry go to the Log Analytics workspace, which
the Bicep provisions with `retentionInDays: 90`. That is the value at
provisioning time; a change in the portal survives until the next Bicep
deployment. Check what each live workspace actually holds:

```
az monitor log-analytics workspace show -g rg-m365-mcp -n m365-mcp-logs --query retentionInDays
```

Change it with
`az monitor log-analytics workspace update -g rg-m365-mcp -n m365-mcp-logs --retention-time <days>`,
and change `retentionInDays` in the Bicep to match so the next deployment does
not put it back. Record the verified value with the rest of the deployment's
own notes, outside this repository.

### Audit trail in Log Analytics

Each audit event is also sent through the Azure Monitor Logs Ingestion API to a
custom table, `M365McpAudit_CL`, in the instance's own Log Analytics workspace
(`m365-mcp-logs`), in the client's subscription. `infra/audit-ingestion.bicep`
defines the table and the data collection rule `m365-mcp-audit-dcr` that feeds
it; `infra/main.bicep` and `infra/container-app.bicep` deploy both and grant the
Container App's system-assigned identity **Monitoring Metrics Publisher on that
rule only**. The identity can append rows to this one stream; it cannot read the
workspace or write anywhere else.

| Column | Type | Meaning |
|---|---|---|
| `TimeGenerated` | datetime | When the server recorded the event (UTC) |
| `EventId` | string | Same value as the `auditLog` table's RowKey, to join the two copies |
| `EntraTenantId` | string | Entra tenant of the caller (`TenantId` is reserved by Log Analytics for the workspace id) |
| `UserId` | string | Entra object id of the caller |
| `UserEmail` | string | Caller's UPN |
| `DeviceLabel` | string | Device label from the session, when present |
| `Operation` | string | e.g. `mail.search_mail`, `sharepoint.read_file`, `auth.login`, `policy.services.set` |
| `TargetResource` | string | Message id, site/path, folder, or the target of an admin change, when the operation has one |
| `Result` | string | `allowed` or `denied` |
| `Reason` | string | Why a call was denied |
| `Source` | string | `mcp` or `http` |
| `ClientIp` | string | Caller IP as the ingress saw it, when known |
| `Before` | string | Policy value before an admin change, as JSON |
| `After` | string | Policy value after it, as JSON |

Retention follows the workspace (90 days in the Bicep). To keep the audit table
longer than the console logs, set it on the table alone:

```
az monitor log-analytics workspace table update -g rg-m365-mcp \
  --workspace-name m365-mcp-logs -n M365McpAudit_CL \
  --retention-time 90 --total-retention-time 730
```

`totalRetentionInDays` in `infra/audit-ingestion.bicep` (and the REST API and
PowerShell) takes 4 through 730 days, or a whole number of years beyond that:
1095, 1460, 1826, 2191, 2556, 2922, 3288, 3653, 4018 or 4383 (three to twelve
years). Five years is **1826**; 1825 is rejected with `InvalidParameter`, and
through Bicep that fails the whole deployment.

The Azure CLI `--total-retention-time` flag only goes up to 2556 (seven years),
so from the CLI the allowed values are 4 through 730, 1095, 1460, 1826, 2191 or
2556. For 2922 and above, deploy `infra/audit-ingestion.bicep` with
`totalRetentionInDays` set, or use the portal, REST API or PowerShell
([Microsoft docs](https://learn.microsoft.com/en-us/azure/azure-monitor/logs/data-retention-configure#configure-table-level-retention)).

`--retention-time` takes 4 through 730 and cannot exceed the total.

Queries (portal: **rg-m365-mcp → m365-mcp-logs → Logs**):

```
// Denied calls in the last 24 hours, by user and reason
M365McpAudit_CL
| where TimeGenerated > ago(24h) and Result == "denied"
| summarize Denials = count(), Operations = make_set(Operation) by UserEmail, Reason
| order by Denials desc

// Everything one user did in a window
M365McpAudit_CL
| where UserEmail =~ "adele@fabrikam.com"
| where TimeGenerated between (datetime(2026-01-01) .. datetime(2026-01-02))
| project TimeGenerated, Operation, TargetResource, Result, Reason, Source, ClientIp
| order by TimeGenerated asc

// Policy changes and refused admin checks
M365McpAudit_CL
| where Operation startswith "policy." or Operation startswith "admin." or Operation endswith "_email_output_policy"
| project TimeGenerated, UserEmail, Operation, TargetResource, Result, Before, After, ClientIp

// Failed sign-ins by address
M365McpAudit_CL
| where Operation in ("auth.login", "auth.device_login") and Result == "denied"
| summarize Failures = count(), Reasons = make_set(Reason) by ClientIp
| order by Failures desc
```

**The `Before` and `After` columns need the current Bicep.** An instance whose
table and data collection rule predate them drops both columns from the Log
Analytics copy without an error; the storage table and the admin screen still
have them. Re-apply `infra/audit-ingestion.bicep` as described below to add
them.

**Pointing Sentinel or another SIEM at it.** The table lives in the client's
workspace, so the client's tooling owns what happens next:

- *Sentinel on this workspace:* enable Microsoft Sentinel on `m365-mcp-logs` and
  the table is immediately available to hunting queries and analytics rules.
  Use the queries above as the starting point for a scheduled rule.
- *Sentinel on a different workspace:* query across workspaces from the central
  one, `workspace("<m365-mcp-logs resource id>").M365McpAudit_CL`, or export
  the table into it with a data export rule.
- *Any other SIEM (Splunk, Elastic, QRadar…):* export the table to an Event Hub
  and point the SIEM's Event Hub connector at it:

  ```
  az monitor log-analytics workspace data-export create -g rg-m365-mcp \
    --workspace-name m365-mcp-logs -n audit-to-siem \
    --tables M365McpAudit_CL \
    --destination <event hub namespace resource id>
  ```

**When a write fails, the server does nothing about it.** It logs
`[auditLog] Failed to send N audit event(s) to Log Analytics` to the console and
drops that batch; requests are not blocked and the server raises no alert of
its own. The storage-table copy is written independently. Detecting a gap is the
client's security tooling's job. Two signals to alert on:

```
// Upload failures reported by the server
ContainerAppConsoleLogs_CL
| where Log_s has "Failed to send" and Log_s has "Log Analytics"

// The audit stream went quiet while the app was serving traffic
M365McpAudit_CL
| summarize Last = max(TimeGenerated)
| where Last < ago(6h)
```

Events are sent in batches of up to 100, at most one second after the first
event in a batch, so a replica killed mid-batch can lose up to a second of
events from Log Analytics. They still reach the storage table.

**Turning it on for an instance deployed before this existed.** The deploy
workflow only swaps the image; it never applies Bicep. Either re-run the full
`az deployment group create` with `infra/main.bicep`, or add just the audit
pieces:

```
az deployment group create -g rg-m365-mcp \
  --template-file infra/audit-ingestion.bicep \
  --parameters location=<region of m365-mcp-logs> workspaceName=m365-mcp-logs \
               dataCollectionRuleName=m365-mcp-audit-dcr \
  --query properties.outputs
# Note logsIngestionEndpoint and dataCollectionRuleImmutableId from the output.

PRINCIPAL=$(az containerapp show -n m365-mcp -g rg-m365-mcp --query identity.principalId -o tsv)
DCR_ID=$(az resource show -g rg-m365-mcp -n m365-mcp-audit-dcr \
  --resource-type Microsoft.Insights/dataCollectionRules --query id -o tsv)
az role assignment create --assignee-object-id "$PRINCIPAL" \
  --assignee-principal-type ServicePrincipal \
  --role "Monitoring Metrics Publisher" --scope "$DCR_ID"

az containerapp update -n m365-mcp -g rg-m365-mcp --set-env-vars \
  AUDIT_LOGS_INGESTION_ENDPOINT=<logsIngestionEndpoint> \
  AUDIT_DCR_IMMUTABLE_ID=<dataCollectionRuleImmutableId> \
  AUDIT_DCR_STREAM_NAME=Custom-M365McpAudit
```

Without `AUDIT_LOGS_INGESTION_ENDPOINT` and `AUDIT_DCR_IMMUTABLE_ID` the server
writes the storage table only. Expect `403` upload failures in the console for
up to about half an hour after the role assignment while it propagates, and the
first rows to take several minutes to appear in a newly created table. Verify
with one tool call, then `M365McpAudit_CL | take 10`.

**Why not Application Insights.** The server already sends console output to
Application Insights, and `trackEvent` would put rows in the same workspace's
`AppEvents` table. It is not used for the audit record because the App Insights
connection string authenticates nothing (anyone holding it can write
indistinguishable rows), telemetry is subject to sampling and the App Insights
daily cap, and events arrive as an untyped property bag in a table shared with
every other custom event. The Logs Ingestion API path accepts only callers
holding the role on this rule and lands typed columns in a table of its own.

### Revision history
```
az containerapp revision list \
  --name m365-mcp \
  --resource-group rg-m365-mcp \
  --query "[].{name:name,image:properties.template.containers[0].image,active:properties.active,created:properties.createdTime}" \
  --output table
```

* * *

## Settings backup

The server snapshots every policy and per-person setting to a write-once Blob
container in its own storage account, and an administrator can restore any
snapshot from the console or with a command. Design, contents and the restore
procedure: [settings backup](settings-backup.md).

### Is it working?

```bash
# Configured? Expect the endpoint, the container and the retention.
az containerapp show -n m365-mcp -g rg-m365-mcp \
  --query "properties.template.containers[0].env[?starts_with(name,'SETTINGS_BACKUP_')].{name:name,value:value}" -o table

# Snapshots are being written. Expect one every 60 to 70 minutes, and one per settings change.
az storage blob list --auth-mode login --account-name stm365mcpbak -c settings-snapshots \
  --prefix snapshots/ --query "sort_by([], &name)[-5:].name" -o tsv

# Nothing has gone unsnapshotted. Expect no rows.
#   M365McpAudit_CL | where Operation == "settings.backup" and Result == "denied"

# The storage account sees the writes, which is what the stale-snapshot alert
# reads. Expect a recent time, under about 75 minutes old. No rows means no write
# has been logged (the alert counts that as zero and fires). A "Failed to
# resolve table" error means the workspace does not know the table at all;
# settings-backup.bicep declares StorageBlobLogs so that cannot happen.
#   StorageBlobLogs | where AccountName == "stm365mcpbak" and OperationName == "PutBlob"
#     and StatusCode == "201" | summarize newest = max(TimeGenerated)

# Both alert rules exist and are enabled.
az monitor scheduled-query list -g rg-m365-mcp \
  --query "[?starts_with(name,'stm365mcpbak-')].{name:name,enabled:enabled}" -o table
```

Listing the blobs needs a blob data role on the container. Owner of the
subscription is not one, so grant yourself Storage Blob Data Reader there first
if the command answers that you lack permission.

The admin console's Settings Backup section shows the same thing: the age of
the last snapshot, and **Attention** when backup is off, the newest snapshot is
over two hours old, or a change has none.

### Turning it on for an existing install

Deployments update the image and never apply Bicep, so an install that
predates this feature has no snapshot account and runs with backup off. It
keeps working; the console says backup is not configured. To turn it on:

```bash
RG=rg-m365-mcp
APP=m365-mcp
ACCOUNT=stm365mcpbak            # globally unique, 3-24 lowercase letters and digits
RUNTIME_PRINCIPAL=$(az identity show -g "$RG" -n "$APP-runtime" --query principalId -o tsv)
WORKSPACE_ID=$(az monitor log-analytics workspace show -g "$RG" -n "$APP-logs" --query id -o tsv)
ACTION_GROUP_ID=$(az monitor action-group show -g "$RG" -n "<action group>" --query id -o tsv)

# 1. The account, container, retention policy (Unlocked), delete lock,
#    lifecycle rule, the runtime identity's role on the container, the write
#    log to the workspace and both alerts. Add alertActionGroupId=<id> so they
#    reach someone. Running this again on an install that already has backup
#    adds whatever it lacks, the stale-snapshot alert included.
az deployment group create -g "$RG" --template-file infra/settings-backup.bicep \
  --parameters accountName="$ACCOUNT" runtimePrincipalId="$RUNTIME_PRINCIPAL" \
               logAnalyticsWorkspaceId="$WORKSPACE_ID" retentionDays=90 \
               alertActionGroupId="$ACTION_GROUP_ID"

# 2. Point the app at it. This creates a new revision.
az containerapp update -n "$APP" -g "$RG" --set-env-vars \
  SETTINGS_BACKUP_BLOB_ENDPOINT="https://$ACCOUNT.blob.core.windows.net/" \
  SETTINGS_BACKUP_CONTAINER=settings-snapshots \
  SETTINGS_BACKUP_RETENTION_DAYS=90
```

The names above are the ones `infra/main.bicep` gives. An instance set up by
hand may use others, so look each one up before running this, and never run
`main.bicep` against it: deploy this module on its own. The workspace has to be
the one that receives the audit trail ([audit trail in Log
Analytics](#audit-trail-in-log-analytics)); it may be in another region. The
module is safe to run again.

An instance whose app has no `$APP-runtime` identity (one that predates the
user-assigned runtime identity) reaches storage some other way; give that
identity's principal id to `runtimePrincipalId` instead. A role assignment can
take a few minutes to apply, so the first snapshots may fail with `HTTP 403`
and raise the alert; the next check, within ten minutes, catches up once it has.

3. Wait for the new revision to serve `/health`, then open Settings Backup in
   the console. Expect a `startup` snapshot within a minute. Change any setting
   and expect a `change` snapshot right after it.
4. Lock the retention policy, as in [go-live item
   8.11](customer-go-live.md#8-policy-set-before-any-agent-gets-access):

   ```bash
   az storage account update -g "$RG" -n "$ACCOUNT" --immutability-state Locked
   ```

   From then on, a template deployment must pass
   `settingsBackupRetentionState=Locked` (or `retentionPolicyState=Locked` to
   the module on its own). Passing `Unlocked` against a locked account fails the
   deployment rather than unlocking anything.

### Who the alert reaches

Without an action group the alert only shows under **Alerts** in the portal.

An email address in an action group gets no alerts until its owner confirms
it. Azure sends the address a message titled "Verify your email for Azure
Monitor action group", with a link and a six-digit code. The owner opens the
link and enters the code on that page. Opening the link without entering the
code confirms nothing, and the code expires 30 minutes after the message is
sent. So have whoever reads that mailbox on hand when you add the address.

The action group shows the address as `Enabled` whether or not it has been
confirmed, so its status proves nothing. A test does. Use **Test action
group** in the portal, or send one from the command line:

```bash
GROUP_ID=$(az monitor action-group show -g "$RG" -n "<action group>" --query id -o tsv)
az rest --method post \
  --url "https://management.azure.com$GROUP_ID/createNotifications?api-version=2023-01-01" \
  --body '{"alertType":"logalertv2","emailReceivers":[{"name":"<receiver name>","emailAddress":"<address>","useCommonAlertSchema":false}]}'
```

A confirmed address gets the test mail within a minute or two. For an address
that has not been confirmed the request is refused with `There are no valid
receivers in the request`, and nothing is sent.

If the code expired, open the action group in the portal and select **Resend**.
Azure mails a new code, and the receiver stays exactly as it was. Don't remove
the address and add it back to get a new code: the re-added receiver loses any
setting you don't repeat, such as the common alert schema, and if the add fails
the group is left without that address. There is no command-line resend, so
this step is in the portal.

An alert that fired before the address was confirmed is not sent again.

### Changing the retention

Raise it with `az storage account update -g "$RG" -n "$ACCOUNT"
--immutability-period <days>`, then update the lifecycle rule and
`SETTINGS_BACKUP_RETENTION_DAYS` to match, most simply by redeploying the
module with the new `retentionDays`. A locked policy can only be lengthened.
Before the lock it can be shortened the same way.

### When an alert fires

**Settings change without a snapshot.** The audit row's `Reason` carries the
error. The usual causes:

- `HTTP 403` from the snapshot store: the runtime identity's role on the
  container is missing or still propagating.
  `az role assignment list --assignee "$RUNTIME_PRINCIPAL" --all -o table` should
  list Storage Blob Data Contributor on `.../containers/settings-snapshots`.
- `HTTP 409`: a blob with that name exists. Names carry a random part, so this
  points at something other than the app writing to the container.
- A storage outage. Nothing to do: a check runs every ten minutes, and the
  first one after storage answers writes a `catch-up` snapshot. The console's
  warning clears when it does.

Take a snapshot from the console once the cause is fixed, rather than wait.

**Settings snapshots stopped.** No snapshot has reached the account for three
hours. Work down this list:

1. Is the app running and serving `/health`? The health probe is what drives
   the snapshot check, so a stopped or crash-looping app takes none.
2. Is backup configured? The `SETTINGS_BACKUP_` check under [Is it
   working?](#is-it-working) should show the endpoint. Unset means every
   snapshot is skipped without an error.
3. What does the app say? Search the console log for `[settingsBackup]`; a
   `403` is the role, as above.
4. Is the write log arriving? If `az storage blob list` shows recent snapshots
   but `StorageBlobLogs` has none, the snapshots are fine and the diagnostic
   setting `snapshot-writes` on the account's blob service is missing or
   pointed elsewhere. Redeploy the module to put it back.

The alert resolves on its own about 30 to 45 minutes after the next snapshot
is logged: Azure resolves a log alert only after more than one healthy
15-minute evaluation. Take one from the console once the cause is fixed.

### Restoring

From the console (Settings Backup, pick a time, Preview, confirm) or, when the
console is down or the install is new, with `node dist/cli/restoreSettings.js`
in the running app or from a workstation. Both are described step by step in
[settings backup](settings-backup.md#restoring). A restore never touches
sessions or agent keys, so it cannot bring back a revoked key or a signed-out
session; to undo a restore, restore the `pre-restore` snapshot it wrote.

### Changing the identity

The delete lock covers everything under the account, so it also refuses the
removal of a role assignment on the container (`ScopeLocked`). To take the role
away from an identity the app no longer uses, remove the lock, delete the
assignment, and run the module again with the new `runtimePrincipalId`, which
puts the lock back.

### Decommissioning

Only when the instance is being retired. Azure refuses each step until the one
before it is done:

1. Stop the app, so no more snapshots are written.
2. Wait for the lifecycle rule to empty the container: `retentionDays` plus a
   day or two after the last snapshot. With the policy locked there is no
   shorter way. While it is still Unlocked, someone with Storage Blob Data
   Owner on the container can remove the policy from each version and delete it.
3. Remove the lock: `az lock delete --name "$ACCOUNT-no-delete" -g "$RG"
   --resource "$ACCOUNT" --resource-type Microsoft.Storage/storageAccounts`.
4. Delete the container: `az storage container-rm delete --storage-account
   "$ACCOUNT" -g "$RG" -n settings-snapshots`. It answers
   `ContainerProtectedFromDeletion` while it still holds a snapshot.
5. Delete the account. It answers `AccountProtectedFromDeletion` while the
   container exists, even an empty one.

* * *

## Troubleshooting

### Issue: MCP calls return 401 / "Session not found"

  1. Check that the user has authenticated: visit `https://your-mcp-host.example.com/api/auth/login` and complete the OAuth flow.
  2. If authentication fails at the Entra redirect: verify the Entra app registration redirect URI matches `https://your-mcp-host.example.com/api/auth/callback` exactly.
  3. If the session exists but calls still fail: the session has passed its 30-day absolute lifetime (`src/services/tokenCache.ts`), or the MSAL refresh token was revoked or expired in Entra. A session left unused for more than 7 days is not ended by that alone: its next request renews it through the refresh token, and fails only if the refresh token no longer works. Either way the user re-authenticates; the extension starts that sign-in on its own from the first tool call the server refuses, and the call's error shows the confirmation code.



### Issue: a tool call returns "internal server error. Reference: …"

The call failed for a reason the client is not shown: a Graph 5xx or 401, a storage or network error, or a bug. The server logged the detail under the same reference. Search the console logs for it:

```
ContainerAppConsoleLogs_CL
| where ContainerAppName_s == "m365-mcp"
| where Log_s contains "<reference>"
```

The line reads `MCP tool <name> error [ref <reference>]:` followed by the error, its Graph status and code where there is one, and each underlying cause. Policy refusals, argument errors and Graph 4xx responses the user can act on are returned to the client as they are and never take this path.

### Issue: SharePoint tools return "No sites enabled"

  1. Navigate to the admin UI: `https://your-mcp-host.example.com/`.
  2. Check **Sites → Allowlist**. Once the list has any entry, a site must be on it to be reachable. An **empty** list allows every site.



### Issue: Container App is down / returning 5xx
```
# 1. Check revision status
az containerapp revision list -n m365-mcp -g rg-m365-mcp \
  --query "[?properties.active].{name:name,health:properties.healthState,replicas:properties.replicas}" \
  --output table

# 2. Check recent logs for the error
az containerapp logs show -n m365-mcp -g rg-m365-mcp --tail 200 | grep -i error

# 3. Force a new revision (restarts all containers)
az containerapp revision restart \
  --name m365-mcp \
  --resource-group rg-m365-mcp \
  --revision $(az containerapp revision list -n m365-mcp -g rg-m365-mcp \
    --query "[?properties.active] | [0].name" -o tsv)
```

### Issue: a new revision never becomes ready, previous revision still serving

Check the new revision's console log for `[startup] FATAL`. The container
refuses to start when `MCP_SESSION_HMAC_KEY` or `MCP_DATA_ENCRYPTION_KEY` is
missing or malformed, or when a Key Vault reference behind one cannot be
resolved. See [Application keys](#application-keys): fix the binding and roll a
new revision. Do not generate a new key to get past it unless you mean to sign
every user out.

### Issue: Azure Table Storage connection errors

The server reaches storage with its runtime identity (see
[Storage access](#storage-access)). A `403 AuthorizationPermissionMismatch` means
the identity has no data role on the account; `KeyBasedAuthenticationNotPermitted`
means something is still presenting an account key to an account that refuses
them, usually an instance whose app predates `AZURE_STORAGE_TABLE_ENDPOINT`.

```
# Which path is the app on? An endpoint means Entra auth.
az containerapp show -n m365-mcp -g rg-m365-mcp \
  --query "properties.template.containers[0].env[?starts_with(name,'AZURE_STORAGE')].{name:name,value:value}" -o table

# Does the runtime identity hold its role on the account?
az role assignment list --scope "$(az storage account show -n stm365mcp -g rg-m365-mcp --query id -o tsv)" \
  --query "[?roleDefinitionName=='Storage Table Data Contributor'].principalName" -o tsv

# Is the account up?
az storage account show -n stm365mcp -g rg-m365-mcp --query "statusOfPrimary" -o tsv
# Expected: available
```

A role assignment made a moment ago can take a few minutes to apply.

### Issue: every call is refused with "This deployment's settings are missing from storage"

A settings table was deleted, emptied or recreated, or a tenant-wide settings
row was deleted, after the tenant had been set up. Every settings reader treats
a missing row as "never configured", which would lift the deny lists, read-only
services, allowed sites, outbound policy and enforced draft mode without a
word, so the server refuses every Microsoft 365 call for the tenant instead
([`settingsIntegrity.ts`](../src/services/settingsIntegrity.ts)). MCP tool calls
return the message above; REST data routes answer 403 with it. A storage outage
is a different case: the check could not read storage, and the answer is a 503
saying so.

How it knows. Each tenant has a marker in the `DeploymentMarker` table, outside
the settings tables, and one row per settings table that is always there once
the marker is: the tenant-wide row itself (`serviceSettings` `enabledServices`,
`readOnlyServices`, `allowedSites`, `agentKeyPolicy`; `OutboundPolicy` and
`EmailOutputModePolicy` `__tenant__`), or a `__settings_sentinel__` row in the
tables that hold one row per entry or per user (`GlobalDenyList`,
`UserDenyList`, `UserServiceOverrides`, `UserMailConfig`). Nothing in the server
deletes them; clearing a list from the console writes an empty list. Do not
delete them by hand.

**Alert.** Each replica logs at most one line per tenant every five minutes while
it is refusing calls:

```
ContainerAppConsoleLogs_CL
| where Log_s startswith "[settings-integrity] ALERT"
```

The line names the missing rows as `table/row`.

**Recovery.**

  1. Open the admin console. A **Settings missing** card at the top of the
     Admin view lists what is missing. The console works while the refusal is on.
  2. Restore the settings: from a backup, or by entering them again in the
     console.
  3. Select **Confirm settings**. Anything still missing is written back at its
     default, which for the deny lists and overrides is empty, and calls are
     allowed again on the next request. The confirmation is in the audit log as
     `policy.settings.confirm`, with the rows that were missing.

Confirming without restoring is the way to accept that the lost settings stay
empty. From a script, `POST /api/manage/settings-integrity` with
`{"confirm": true}` does the same; `GET` on the same route returns the state.

**What it cannot see.** If the `DeploymentMarker` table is lost along with the
settings, for example a new storage account, the tenant reads as a new install.
A single user's row lost from a per-user table, with the table's sentinel row
still there, is not detected either.

### Issue: OAuth redirect URI mismatch (after domain change)
```
# Update the secrets and create a new revision
az containerapp secret set -n m365-mcp -g rg-m365-mcp \
  --secrets \
    oauth-redirect-uri="https://your-mcp-host.example.com/api/auth/callback" \
    frontend-url="https://your-mcp-host.example.com/"

# Force a NEW revision to pick up secret changes.
# `revision restart` is NOT enough: it restarts the replicas but they come back
# with the revision's original secret values. Verified on example-mcp.
az containerapp update -n m365-mcp -g rg-m365-mcp --revision-suffix "$(date +%Y%m%d%H%M)"
```

Always verify the value the container actually resolved, rather than the value
the platform reports for the secret. The two disagree after a plain restart:

```
az containerapp exec -n m365-mcp -g rg-m365-mcp --command "printenv FRONTEND_URL"
```

Note: `--query "[?properties.active][0].name"` silently returns empty. If you
need the active revision name, the working form is
`--query "[?properties.active] | [0].name"`.

* * *

## Scaling

### Current configuration

  * **Min replicas:** 1 by default, set by the Bicep `minReplicas` parameter. 1 keeps one replica warm, so users never wait on a cold start. 2 keeps a second one running as well ([below](#keeping-a-second-replica-running)).
  * **Max replicas:** 3
  * **Scale trigger:** HTTP concurrent requests ≥20 per replica

Read what the app is actually running, not what the template says:

```
az containerapp show -n m365-mcp -g rg-m365-mcp \
  --query "properties.template.scale.{min:minReplicas,max:maxReplicas}" -o table
```

### Keeping a second replica running

With one replica, a crash cuts every user off until the platform starts a
replacement, which takes as long as a cold start (10-30 seconds, longer if the
image has to be pulled again). With `minReplicas` at 2 the other replica keeps
serving: the requests that were running on the replica that died fail, and the
next ones go to the survivor. Every session, the MSAL token cache, agent keys
and the policy tables are in Table Storage, so the survivor serves the same
users with nothing to sign in again.

**What it costs.** One more replica of 0.5 vCPU and 1 GiB, running all month.
At the Consumption list prices for East US when this was written (vCPU $0.000024
per second active and $0.000003 idle, memory $0.000003 per GiB-second either
way), a 30-day month is about **$11.66** for a replica that sits idle and
**$38.88** for one that is busy the whole time. A second replica splits the
traffic with the first, so the real figure lands between the two; budget the
higher one. Request charges do not change, since the same requests are only
split two ways. Prices vary by region and change; check the Container Apps
pricing page for yours.

**What it does not cover.**

- Requests that were running on the replica that died fail. Clients retry
  them.
- A device-code sign-in (`/api/auth/device`) polls Entra from the replica it
  started on. If that replica dies before the user finishes, the sign-in is
  lost and has to be started again. Browser sign-in has no such state: the
  PKCE verifier, nonce and state travel in cookies, so `/api/auth/login` and
  `/api/auth/callback` can land on different replicas.
- Logout and session purges reach the other replica within
  `SESSION_REVALIDATE_MS` (30 seconds), the same bound as with three replicas
  under load: it re-reads a cached session from storage at most that often.
  Agent-key revocation is checked against the key row on every request; in
  the check below the other replica refused a revoked key on the very next
  request. The documented bound is still 30 seconds ([agent
  keys](agent-api-keys.md#how-fast-a-revocation-takes-effect)).
- Each replica counts the rate limits on its own, so one client address can
  reach twice each limit at all times, not only under load ([rate
  limiting](#rate-limiting-and-ingress-restriction)).

These were checked against two replicas sharing one store, with one of them
killed while requests were running: `dev/two-replica-check.js` runs the same
checks, locally with `npm run check:two-replica` once Azurite is up (`npx
azurite-table --inMemoryPersistence --silent`), and in CI on every change.

**New install.** Pass the parameter to the template, `infra/main.bicep` or
`infra/container-app.bicep`:

```
az deployment group create --resource-group "$RG" \
  --template-file infra/main.bicep \
  --parameters ... minReplicas=2
```

**Existing install.** The deploy workflow does not apply Bicep, so set it on the
app:

```
az containerapp update -n m365-mcp -g rg-m365-mcp --min-replicas 2
```

This creates a new revision with the same image and settings. To go back to
one, run it again with `--min-replicas 1`.

**A deploy does not reset it.** The deploy workflow and `infra/deploy.sh`
change only the image (and, in the workflow, the ingress port and the
container's probes); none of them sets the scale block, and
`src/__tests__/minReplicasInvariant.test.ts` fails if one starts to. A re-run
of the **template** is different: it applies its own `minReplicas`, which is 1
unless you pass it. If you re-run the template on an instance that keeps two
replicas, pass `minReplicas=2` again, then read the value back with the
command above.

**Two replicas in one data center.** A second replica survives a crash, not a
zone outage: without zone redundancy both can run in the same zone. The
templates' `zoneRedundant` option spreads them, and has to be chosen when the
environment is created; an existing install moves to a new environment. Both
are in [zone redundancy](zone-redundancy.md).



### Adjusting scale limits
```
# Increase max replicas (e.g., ahead of a large all-hands event)
az containerapp update \
  --name m365-mcp \
  --resource-group rg-m365-mcp \
  --max-replicas 5

# Scale to zero when idle (cost optimization for dev/test environments only)
az containerapp update \
  --name m365-mcp \
  --resource-group rg-m365-mcp \
  --min-replicas 0
```

Setting min-replicas to 0 causes cold starts of 10-30 seconds. Do not set this on the production instance — users will see authentication timeouts on the first request after an idle period.

### Rate limiting and ingress restriction

Container Apps ingress has no native rate limit, so the server limits its
unauthenticated routes itself: `/api/auth/login`, `/api/auth/device`,
`/api/auth/install-poll`, `/api/auth/install-confirm`, `/api/mcp`, and the
index changes webhook's `POST /api/index/changes` and
`GET /api/index/changes/{changeId}`, which share one window and are counted
only while the webhook is on ([index changes](index-changes.md#who-can-reach-it)). Each client address gets a fixed
one-minute window per route, counted in the replica's memory. Over the limit,
the route answers `429` with `Retry-After` and the handler never runs.

| Route | Default per address per minute | Override |
|---|---|---|
| `login` | 30 | `RATE_LIMIT_LOGIN_PER_MINUTE` |
| `device` | 10 | `RATE_LIMIT_DEVICE_PER_MINUTE` |
| `install-poll` | 120 | `RATE_LIMIT_INSTALL_POLL_PER_MINUTE` |
| `install-confirm` | 30 | `RATE_LIMIT_INSTALL_CONFIRM_PER_MINUTE` |
| `mcp` | 1200 | `RATE_LIMIT_MCP_PER_MINUTE` |
| `index-changes` | 60 | `RATE_LIMIT_INDEX_CHANGES_PER_MINUTE` |

The defaults are sized for an office behind one NAT address, not for one user.
`device` is the tightest because every call starts a device-code flow that polls
Entra in the background for up to fifteen minutes. The install scripts poll every
two seconds and back off on a `429`, so a burst of installs from one office slows
down rather than failing.

Things to know:

  * **Body size.** `/api/mcp` refuses a request body over `MCP_MAX_BODY_BYTES`
    (default 16 MiB) with `413` before it parses the body and before it looks
    up a session, first on the declared `Content-Length` and then on the
    bytes actually received, so a client that lies about its length gains
    nothing. The default is sized to the largest call the shim makes on its
    own: one local file at its 10 MB cap, inlined as base64 (about 13.3 MiB).
    Several large local attachments on one `create_draft` or `send_mail` can
    still go over it; share a link for those, or raise the variable. Lowering
    the cap below about 14 MiB breaks shim uploads of files the shim accepts.
    Put a limit of the same size at the ingress as well, so the bytes never
    reach a replica: Container Apps ingress has no body limit of its own,
    Front Door and Application Gateway both do.
  * **Per replica.** The count lives in each replica's memory, so an address can
    reach the limit times the replica count before every replica refuses it.
    That is deliberate: the limiter makes the routes cost something to hammer,
    it does not meter them, and a shared counter would put a storage round trip
    in front of every MCP call. The window also starts over on a replica that
    restarts or a revision that rolls. With the template's `maxReplicas: 3` the
    worst-case ceiling per address per minute is:

    | Route | One replica | Two replicas | Three replicas |
    |---|---|---|---|
    | `login` | 30 | 60 | 90 |
    | `device` | 10 | 20 | 30 |
    | `install-poll` | 120 | 240 | 360 |
    | `install-confirm` | 30 | 60 | 90 |
    | `mcp` | 1200 | 2400 | 3600 |

    An instance that keeps a second replica running (`minReplicas` 2) is
    always in the two-replica column, not only under load. Raise
    `--max-replicas` and the ceiling rises with it. A source spread over
    many addresses is not slowed at all. Both are why a production instance
    puts an edge limit in front ([below](#production-ingress-edge-rate-limit-and-body-size)).
  * **Client address.** The limiter keys on the entry the ingress appended to
    `X-Forwarded-For` (the rightmost one), never on entries the client sent.
    IPv6 clients are grouped by `/64`. If you put Front Door or an Application
    Gateway in front of the app, set `RATE_LIMIT_TRUSTED_PROXY_HOPS=2`, or every
    user shares the proxy's bucket.
  * **Seeing it fire.** The first refusal for an address in a window logs
    `rate limit: <route> refused <address> over <n>/min` at warning level.
  * **Turning a route off.** Set its variable to `0`.

```
az containerapp update -n m365-mcp -g rg-m365-mcp \
  --set-env-vars RATE_LIMIT_MCP_PER_MINUTE=2400
```

**If your users always connect from known addresses**, restrict ingress as well.
This is the stronger control: requests from anywhere else are refused at the
edge and never reach the app. It only fits a tenant whose users reach the server
from named egress ranges (an office, a VPN, a proxy). Remote users on home
connections will be locked out, and so will Microsoft's sign-in redirect back to
`/api/auth/callback` if the browser is outside the allowed ranges.

```
az containerapp ingress access-restriction set -n m365-mcp -g rg-m365-mcp \
  --rule-name office --action Allow --ip-address 203.0.113.0/24
az containerapp ingress access-restriction list -n m365-mcp -g rg-m365-mcp
az containerapp ingress access-restriction remove -n m365-mcp -g rg-m365-mcp --rule-name office
```

Once any `Allow` rule exists, every address not on the list is denied. The deploy
workflow only swaps the image, so restrictions you set survive deploys.

### Production ingress: edge rate limit and body size

The in-app limiter above is a floor, not the production control. A production
instance sets two limits in front of the app, and verifies both, before it takes
users ([go-live item 3.4](customer-go-live.md#3-hostname-redirect-uri-and-frontend-url)).
Neither is in the Bicep: where they live depends on what the tenant already runs
at its edge, so they are an operator setting recorded with the deployment.

**What sits in front of the app today.** Container Apps ingress terminates TLS
and forwards. It has no rate limit and no configurable request body limit. The
Azure Functions host inside the container refuses a body over
`FUNCTIONS_REQUEST_BODY_SIZE_LIMIT` bytes, 104857600 (100 MB) by default, and
that is the only body cap an instance has until you add one.

**1. A body cap.** Size it to `MCP_MAX_BODY_BYTES`, 16777216 (16 MiB) by default
([body size](#rate-limiting-and-ingress-restriction) above). That cap is
`/api/mcp`'s own, sized to the largest call the shim makes, and no other route
legitimately takes a bigger body: inline attachments arrive base64 in the JSON
body, a third larger than the file, and anything over about 12 MB of file goes
as a SharePoint or OneDrive link instead. So the host and edge carry the same
number, one value for the whole host. A higher host or edge cap only carries
bodies between the two values to a replica for `/api/mcp` to refuse; a lower
one breaks shim uploads the app accepts. If you raise `MCP_MAX_BODY_BYTES`,
raise both caps below to the same value in the same change. Set it in two
places so it holds whether or not an edge is present:

```
# In the app: the host refuses anything larger before a handler runs.
az containerapp update -n m365-mcp -g rg-m365-mcp \
  --set-env-vars FUNCTIONS_REQUEST_BODY_SIZE_LIMIT=16777216
```

and at the edge, if there is one. Do not use `GreaterThan` on the header.
Front Door documents `GreaterThan` and its relatives as size constraints on the
matched value's length in bytes, not a numeric comparison
([Front Door](https://learn.microsoft.com/azure/web-application-firewall/afds/waf-front-door-custom-rules#size-constraint)),
so `Content-Length` `GreaterThan 16777216` asks whether the header is longer
than sixteen million characters and never fires. Application Gateway does not
document numeric semantics for that operator on a header either, so the same
rule there would rest on an assumption. A regular expression is a string match
on both, with no such question, so the edge rule is a `RegEx` match on
patterns that together match exactly the decimal values above the cap.

Front Door's regex dialect rejects capturing subexpressions, among other
constructs
([Front Door](https://learn.microsoft.com/azure/web-application-firewall/afds/waf-front-door-custom-rules#priority-action-types-and-match-conditions)),
so the patterns use no parentheses at all. Each is anchored on its own and goes
in as a separate match value of the one condition; a condition with several
match values fires when any of them matches, on Front Door and Application
Gateway alike. For 16777216, nine values:

```
^0*[1-9][0-9]{8,}$
^0*[2-9][0-9]{7}$
^0*1[7-9][0-9]{6}$
^0*16[89][0-9]{5}$
^0*167[89][0-9]{4}$
^0*1677[89][0-9]{3}$
^0*16777[3-9][0-9]{2}$
^0*167772[2-9][0-9]$
^0*1677721[7-9]$
```

Together they match 16777217 and up, any value of nine or more digits, and
leading zeros; none matches 16777216 or anything below. If you raise
`MCP_MAX_BODY_BYTES`, the values have to be rebuilt for the new limit and
checked against it before they go in the policy. Save them one per line in
`content-length-patterns.txt`; `grep -f` treats each line as its own pattern
and reports a match if any one matches, the same rule the WAF applies:

```
LIMIT=16777216
for v in $((LIMIT - 1)) $LIMIT $((LIMIT + 1)) 0$((LIMIT + 1)) $((LIMIT * 10)); do
  printf '%s ' "$v"; echo "$v" | grep -Eqf content-length-patterns.txt && echo block || echo pass
done
# Expected: pass, pass, block, block, block.
grep -c '[()]' content-length-patterns.txt
# Expected: 0. No groups of any kind, so nothing Front Door rejects.
```

`grep` is a different regex engine from either WAF's, so this shows the values
are right, not that Azure accepts and enforces them. What establishes that is
the over-cap request in the verification below getting the WAF's `403`: a
value Azure refused would fail the policy update, and one it accepted but
read differently would let the request through to the host's `413`. Record
the policy update's output and that `403` in the go-live record.

  * **Application Gateway WAF:** not `maxRequestBodySizeInKb`. The current WAF
    engine (CRS 3.2 and later) accepts at most 2 MB there, so with request body
    enforcement on, every inline attachment over about 1.5 MB is refused at the
    gateway long before the 16 MiB cap. Turn request body enforcement **off**
    (`requestBodyEnforcement: false`; inspection stays on, up to its own
    2 MB inspect limit) and add a custom rule, priority 1, matching
    `RequestHeaders` selector `Content-Length`, operator `Regex`, the nine
    values above as its match values, with action `Block`.
    [Microsoft's limit](https://learn.microsoft.com/azure/web-application-firewall/ag/application-gateway-waf-request-size-limits).
  * **Front Door WAF:** a custom rule matching `RequestHeader` selector
    `Content-Length`, operator `RegEx`, the nine values above as its match
    values, with action `Block`.

Either rule reads the declared length only. A chunked request carries no
`Content-Length`, passes the edge, and is held to the in-app cap instead,
which is why the in-app setting stays on behind an edge too. A WAF block
answers `403`, and the host's cap answers `413`, so the verification below can
tell which one fired.

**2. An edge rate limit.** Front Door Premium with a WAF policy (Standard cannot
close the direct path; see 3), or
an Application Gateway WAF v2, in front of the custom hostname. Two rate-limit
custom rules, both grouped by client address:

| Rule | Match | Threshold per minute per address | Why |
|---|---|---|---|
| `device-start` | path begins `/api/auth/device` | 10 | Each call starts a fifteen-minute background poll against Entra. Same as the app's one-replica limit, so on Front Door Premium the edge holds it near that whatever the app's replica count, with some overshoot from server-counter lag; see below. On Application Gateway the ceiling is this threshold times the gateway's instance count; see below |
| `whole-host` | every request | 1500 | Above the app's `mcp` limit plus installer polling for one office behind one NAT address, so the app's own `429` is what a busy legitimate client sees first and the edge catches what the per-replica ceiling lets through |

Change a threshold here when you change the matching `RATE_LIMIT_*` variable, or
the two disagree about which one a user hits. Neither edge keeps one counter for
the whole service, so neither threshold is exact:

  * **Front Door** keeps counters on each of its servers, and they lag each
    other. A client usually reaches the same server and is blocked at the
    threshold, but a client that opens a new connection per request can land
    on a server whose counters have not caught up, and that first request
    passes. Microsoft says that below about 200 requests a minute some
    requests over the threshold get through
    ([Microsoft](https://learn.microsoft.com/azure/web-application-firewall/afds/waf-front-door-rate-limit#rate-limits-and-azure-front-door-servers)).
    `device-start` at 10 is well under that, so treat it as a soft cap that
    stops a sustained flood rather than an exact 10: the app's own
    per-replica limit is still what holds a single address to a precise
    count. `whole-host` at 1500 is above the range Microsoft warns about.
  * **Application Gateway v2** keeps a separate counter on every gateway
    instance ([Microsoft](https://learn.microsoft.com/azure/web-application-firewall/ag/rate-limiting-overview#rate-limiting-details)).
    When the gateway scales out, one address spread across instances gets up
    to the threshold times the instance count. Cap autoscale with
    `--max-capacity` and record that number; the ceiling is threshold times
    it. At a maximum of three instances `device-start` allows up to 30 a
    minute, the same as the app's three-replica ceiling, so the gateway adds a
    cap that does not grow with the app but does not tighten it. To hold
    `device-start` near 10 on a gateway with a larger maximum, lower its
    threshold to 10 divided by the maximum instance count, rounded up, and
    accept that a gateway running fewer instances is stricter than that.

```
# Application Gateway: the maximum instance count the ceiling is computed from.
az network application-gateway show -n <gateway> -g <gw-rg> \
  --query "{autoscale:autoscaleConfiguration, capacity:sku.capacity}"
# Expected: maxCapacity set (or a fixed sku.capacity), recorded with the thresholds.
```

**3. Close the direct path.** An edge that can be walked around is not a limit.
The `containerAppFqdn` (`*.azurecontainerapps.io`) answers anyone unless ingress
is restricted, so behind an edge the edge has to be the only way in:

  * **Application Gateway:** an ingress `Allow` rule for the gateway's own public
    address, and nothing else. That address belongs to this tenant's gateway
    alone, so the rule admits no one else's traffic.
  * **Front Door: Premium with Private Link, and the environment's public network
    access disabled.** The origin is reached over a private endpoint, so the
    `*.azurecontainerapps.io` name answers no one on the internet, another
    Front Door profile included. Private Link to Container Apps needs a workload
    profiles environment.
  * **Front Door Standard is not a supported edge for this server.** Do not
    restrict ingress to the `AzureFrontDoor.Backend` service tag and call the
    path closed. Those ranges are shared by every Front Door profile in Azure,
    so anyone can create their own profile, point it at this FQDN and reach the
    app without passing this deployment's WAF or rate limits. Microsoft's
    [origin security guidance](https://learn.microsoft.com/azure/frontdoor/origin-security#front-door-identifier)
    says IP filtering alone is not enough and the origin must also check the
    `X-Azure-FDID` header against its own profile's ID. Container Apps access
    restrictions take IPv4 ranges only and cannot match a header, and the app
    does not check `X-Azure-FDID` either, so on Standard there is nowhere to
    make that check. Use Premium, or an Application Gateway.

Then set `RATE_LIMIT_TRUSTED_PROXY_HOPS=2`, or every user shares the edge's
bucket and every audit row records the edge's address.

**Verify all three** from a machine outside the allowed ranges for the direct
check, and from an ordinary client for the rest. Record the output in the
go-live record.

```
HOST=https://your-mcp-host.example.com
FQDN=https://$(az containerapp show -n m365-mcp -g rg-m365-mcp \
  --query properties.configuration.ingress.fqdn -o tsv)

# Body cap: one byte over is refused before any handler reads it. Aimed at a
# REST route, not /api/mcp: /api/mcp answers 413 on its own at the same size,
# so it cannot show whether the host and edge caps are set.
head -c 16777217 /dev/zero | curl -s -o /dev/null -w '%{http_code}\n' \
  -X POST -H 'Content-Type: application/json' --data-binary @- "$HOST/api/mail/send"
# Expected behind an edge: 403, the WAF's block. A 413 there means the edge
# rule did not fire and the host caught the body after it crossed the edge.
# Expected with no edge: 413, from the host. A 401 means neither cap is set
# and the body reached the handler.
# The same request a megabyte under the cap reaches the handler instead.
head -c 15728640 /dev/zero | curl -s -o /dev/null -w '%{http_code}\n' \
  -X POST -H 'Content-Type: application/json' --data-binary @- "$HOST/api/mail/send"
# Expected: anything but 413 (no credentials, so the app refuses it).

# Edge rate limit: /health has no in-app limit, so a 429 here is the edge's.
# Parallel, so 1600 requests land inside one minute.
# Behind an Application Gateway, send 1600 times its current instance count
# instead: each instance counts on its own, so 1600 spread over several may
# never cross one instance's threshold.
seq 1 1600 | xargs -P 32 -I{} curl -s -o /dev/null -w '%{http_code}\n' "$HOST/health" \
  | sort | uniq -c
# Expected: some 429s. All 200 means no edge limit is in force.

# Application Gateway body cap: the custom rule, not WAF body enforcement.
az network application-gateway waf-policy show -n <policy> -g <gw-rg> \
  --query "{enforcement:policySettings.requestBodyEnforcement, rules:customRules[?action=='Block'].{name:name, match:matchConditions}}"
# Expected: enforcement false, and a rule matching RequestHeaders Content-Length
# with operator Regex and the nine values above.

# Front Door body cap: the same rule on the Front Door WAF policy.
az network front-door waf-policy show -n <policy> -g <fd-rg> \
  --query "customRules.rules[?action=='Block'].{name:name, match:matchConditions}"
# Expected: a rule matching RequestHeader Content-Length with operator RegEx
# and the nine values above.

# Direct path closed.
curl -s -o /dev/null -w '%{http_code}\n' --max-time 10 "$FQDN/health"
# Expected: 403 or a refused connection, never 200.
```

Behind Front Door, also record that the origin is private, since a `403` from the
direct FQDN alone does not show another Front Door profile is refused:

```
# Front Door: the origin uses Private Link and the connection was approved.
az afd origin show -g <fd-rg> --profile-name <profile> --origin-group-name <group> \
  --origin-name <origin> --query "sharedPrivateLinkResource.{target:privateLink.id, status:status}"
# Expected: the Container Apps environment's resource ID, and "Approved".
az containerapp env show -n <env> -g rg-m365-mcp \
  --query properties.publicNetworkAccess
# Expected: "Disabled".
```

The rate-limit loop takes the client's address over the edge threshold for a
minute; run it from a machine whose users can wait that long. On an instance
with no edge, the body check still applies (the host's cap answers `413`) and the
other two are recorded as not applicable, with the reason, in the record.

### Right-sizing vCPU/memory
```
# Current allocation: 0.5 vCPU / 1 GiB — adequate for up to ~20 concurrent users
# To increase (requires a new revision):
az containerapp update \
  --name m365-mcp \
  --resource-group rg-m365-mcp \
  --cpu 1 --memory 2Gi
```

* * *

## Image updates and rollback

### Normal update path (CI/CD)

Push to `main` on `your-org/your-deploy-fork` (which the fork sync does for
you). With `AUTO_UPDATE=true`, the deploy starts when the fork's CI run on that
commit succeeds, not on the push itself; a red CI run deploys nothing and the
instance keeps serving what it had. If `main` has moved on by the time CI
finishes, the run skips and leaves the newer commit to its own CI run, so a slow
CI run cannot roll an instance backwards. GitHub Actions builds, tags (`sha-<short>` \+ `latest`),
rolls the Container App, and then runs a post-deploy smoke that waits for
`/health` to report the commit it just built and checks the frontend URL serves
the admin SPA. A green deploy run means the new commit is live; with a
`SMOKE_AGENT_KEY` set on the fork it also means one real read per service
worked ([Functional smoke](#functional-smoke)).

Before it rolls the image, the workflow converges the Container App's ingress
`targetPort` to the port the image binds (8080 since the non-root image). The deploy only swaps the image and never applies Bicep, so
without this step a port change in the image strands every tenant on its old
revision: that is what happened from 2026-09-26 until the step was added. The step is
a no-op when the port already matches. The Dockerfile, the Bicep `targetPort`
and each workflow's `CONTAINER_PORT` are pinned together by
`src/__tests__/containerPortInvariant.test.ts`, so change all of them or none.

For a **pinned** instance (`AUTO_UPDATE` unset), dispatch the sync and then the
deploy by hand. A manual dispatch does not wait for CI, which is what makes it
the rollback path while `main` is red; check the CI run on the commit first when
you are rolling forward:

```
gh workflow run "Sync from canonical" -R your-org/your-deploy-fork
gh workflow run the deploy workflow -R your-org/your-deploy-fork            # builds the fork head
gh workflow run the deploy workflow -R your-org/your-deploy-fork -f tag=sha-<short>   # or an existing image
```

### Functional smoke

The deploy steps prove the right image is serving. The workflow's last job,
**Functional smoke (read-only agent key)**, proves it works: it runs
`scripts/post-deploy-smoke.js` against the app as the owner of a read-only
[agent key](agent-api-keys.md#first-party-use-the-post-deploy-smoke), so every
Graph call it makes is real. The unit suite mocks Graph and the storage SDK,
which is why a missing consent, a storage client built the wrong way, or a query
option Graph rejects for one endpoint can pass CI and fail the first live call.
This job is that first call, made by the pipeline rather than by a user.

It is optional. Without the repository secret `SMOKE_AGENT_KEY` the job passes
with a notice. Setting it up is [go-live item 10.5](customer-go-live.md#10-first-user-first-call-sign-off).

What it checks, in order, and what a failure usually means:

| Check | Fails when | Look at |
|---|---|---|
| `/health` | Not JSON, or not the deployed sha | The deploy job's own smoke; this should not fail alone |
| `initialize`, `tools/list` | `/api/mcp` errors or lists nothing | Console log for the request |
| key recognised | `tools/list` shows `set_email_output_mode`, which no key is ever shown | The key was revoked, expired, or its owner signed out: mint a new one. Also what a tenant-settings read failure looks like, so check the console log if the key is good |
| no write tool listed | The key can write somewhere | The key was minted or edited without read-only on every service; replace it. The write probes are skipped |
| services as expected | Only with `SMOKE_EXPECT_SERVICES` set: a service missing from or added to `tools/list` | Tenant enabled services, the owner's per-user overrides, the key's policy |
| `read <tool>` | A real read on a held service failed | The detail is Graph's error: a missing consent (item 2.4), a storage or Graph defect in the release. "Must sign in again" means the owner's refresh token lapsed, not a code fault |
| `write <tool> refused` | A write on a read-only service was not refused as read-only | The read-only gate in `tools/call`. The probe's ids are refused by argument validation, so nothing was written |
| `<service> outside the key refused` | A tool of a service the key does not hold answered | The key's service gate in `tools/call` |
| `POST /api/mail/settings refused` | A key changed the owner's email output mode | `manageEmailSettings.ts`. The body only ever asks for draft |
| admin API refused | `/api/manage/agent-keys` answered a bearer key | The console-session check (threat model 7.3) |
| logout refused | A key signed its owner out | `logout.ts`. A broken gate here ends every session the owner has, the key's included, so the next run fails at "key recognised" too |

A failure fails the deploy run and opens an issue titled *Post-deploy
functional smoke failing* on the fork with the table above filled in, or
comments on the one already open. GitHub turns Issues off on a new fork; turn
them on, or the red run is the only signal. A failed smoke does not roll back:
the instance stays on the new revision, and the decision to roll back
([Rollback](#rollback)) is the operator's, since most failures here are a
credential or consent to fix rather than a bad image.

Every probe call is audited under the key's device label
(`agent-key:<label>#<keyId>`), so a run shows in the audit log as a short burst
of `allowed` reads and `denied` refusals from that label.

### Manual deploy
```
cd ~/Git/m365-mcp-m365-mcp
./infra/infra/deploy.sh --tag v1.2.0
```

Break-glass only: a manual image tag does not correspond to a fork commit, which
makes "what is running?" unanswerable from `/health`.

### Rollback
```
# List recent revisions to find the prior good image
az containerapp revision list -n m365-mcp -g rg-m365-mcp \
  --query "[].{name:name,image:properties.template.containers[0].image,active:properties.active}" \
  --output table

# Roll back to a prior image tag
az containerapp update -n m365-mcp -g rg-m365-mcp \
  --image somamcpacr.azurecr.io/m365-mcp:sha-<previous-short-sha>
```

Then confirm with `curl -fsS https://your-mcp-host.example.com/health`. If the
instance is tracking upstream, the next canonical merge will roll it forward
again; pin it (`gh variable delete AUTO_UPDATE`) if you need it to stay put.

* * *

## Secret rotation

Every rotation below ends with a **new revision**, not a restart. A restarted
replica comes back with the revision's original secret values (see the redirect
URI section above).

### AZURE_CLIENT_SECRET (recommended every 12 months)

  1. Entra ID → App registrations → your M365 MCP app registration → Certificates & secrets → New client secret → copy value. Leave the old secret in place.
  2. Write it to the vault as a new version, point the reference at it, and roll a new revision (variables as in [Storage: Key Vault references](#storage-key-vault-references)):
```
SECRET_URI=$(az keyvault secret set --vault-name "$VAULT" -n azure-client-secret \
  --value "<new-value>" --query id -o tsv)

az containerapp secret set -n m365-mcp -g rg-m365-mcp \
  --secrets "azure-client-secret=keyvaultref:${SECRET_URI},identityref:${IDENTITY}"

az containerapp update -n m365-mcp -g rg-m365-mcp --revision-suffix "$(date +%Y%m%d%H%M)"
```
     Rotating the client secret does not sign anyone out. The next Bicep deployment writes whatever its `azureClientSecret` parameter holds, so update that too.

  3. Verify sign-in and one tool call, then delete the old secret from the Entra app registration.



### MCP_SESSION_HMAC_KEY and MCP_DATA_ENCRYPTION_KEY

These have their own section, [Application keys](#application-keys), because
rotating either one signs every user out.

### Credential envelope row binding (MCP_ENVELOPE_REQUIRE_AAD)

Stored access tokens and the MSAL cache are AES-256-GCM envelopes under the
one `MCP_DATA_ENCRYPTION_KEY`. Each envelope is bound to its table, partition,
row and column through GCM additional authenticated data, so an envelope
copied from one user's session row into another's fails to decrypt instead of
handing the second session the first user's Graph token.

A session row's access-token envelope also binds that row's `userId`,
`homeAccountId` and `tenantId`. `homeAccountId` picks the MSAL account a silent
refresh draws on, so without this a storage writer holding any session could
point it at another user's account. With it, an edited row fails to decrypt and
the session fails authentication.

Envelopes written by older releases carry no binding, or bind the row but not
its identity columns. The server still reads them, and rewrites each one fully
bound the first time it reads it. To finish the migration and close the window
for good:

  1. Deploy the release and leave it running long enough for active sessions to be read (an hour covers every active user, since access tokens refresh hourly).
  2. Open the user list in the admin UI once. Listing reads every session row, which rebinds the dormant ones too.
  3. Turn off legacy reads: `az containerapp update -n m365-mcp -g rg-m365-mcp --set-env-vars MCP_ENVELOPE_REQUIRE_AAD=true MCP_SESSION_REQUIRE_IDENTITY_BINDING=true`

After step 3 an unbound or row-only envelope is treated like a tampered one:
that session fails authentication and the user signs in again. So does a
session row with no envelope at all. `MCP_SESSION_REQUIRE_IDENTITY_BINDING=true`
on its own already refuses unbound session envelopes; `MCP_ENVELOPE_REQUIRE_AAD`
is still what covers the MSAL cache. If you set `MCP_ENVELOPE_REQUIRE_AAD=true`
under an earlier release, repeat steps 1 and 2 after upgrading before you add
the second variable. If you would rather not wait,
skip to step 3 directly and accept that every user re-authenticates once, or run
`infra/scripts/purge-credentials.sh` for the same effect.

The admin console reports where this stands. The **Readiness** panel at the top
of the Admin view shows each variable as *Enforced* or *Open*, with the raw
value beside it so a near miss (`yes`, `1`) is visible, and
`GET /api/manage/readiness` (Global Administrator, console session) returns the
same report as JSON. Until both read *Enforced* the window is open, however
long ago the release was deployed. Nothing else notices, so check the panel
rather than relying on memory of having run step 3.

### MSAL token cache: one row per account

`mcpMsalCache` holds one row per signed-in account: partition `account`, row
key the account's MSAL home account id (`<object id>.<tenant id>`, the same value
as `homeAccountId` on that user's `mcpSessions` rows). Each row is that
account's refresh token cache as an AES-256-GCM envelope bound to the row.
Writes are conditional on the row's ETag, so two replicas refreshing the same
user cannot silently overwrite each other.

Releases before this kept every account in one row (partition `cache`, row
`msal-token-cache`). The server splits that row into per-account rows and
deletes it the first time any replica reads the cache after the upgrade; nobody
has to sign in again. During a rolling deploy a replica still on the old release
can write the shared row back. It is split again the next time a replica
starts, and an account that already has its own row keeps it. If the shared row
cannot be decrypted (a rotated `MCP_DATA_ENCRYPTION_KEY`), it is left in place
and logged; delete it, or run `infra/scripts/purge-credentials.sh`.

To sign one user out of Graph access everywhere, delete their row:

```
az storage entity delete --account-name <storage account> --table-name mcpMsalCache \
  --partition-key account --row-key '<object id>.<tenant id>'
```

Every replica sees the row gone on that user's next token refresh (within the
hour, as access tokens expire) and the user signs in again. This removes the
server's copy only; revoke the user's sessions in Entra as well if the refresh
token itself may have leaked.

### AZURE_CREDENTIALS (deploy service principal)

```
SP_APP_ID=$(az ad sp list --display-name gh-actions-m365-mcp --query '[0].appId' -o tsv)
az ad sp credential reset --id "$SP_APP_ID" --sdk-auth | gh secret set AZURE_CREDENTIALS -R your-org/your-deploy-fork
gh workflow run the deploy workflow -R your-org/your-deploy-fork    # prove it
```

Deploys authenticate to ACR with this principal (`az acr login`); there is no
ACR admin user and no `ACR_PASSWORD` secret.

### CANONICAL_SYNC_TOKEN

A fine-grained PAT with Contents: Read on `standardgauge/m365-mcp`, shared across
the forks, expiring 2027-09-04. Mint the replacement, `gh secret set
CANONICAL_SYNC_TOKEN` on every fork, then dispatch `Sync from canonical` on one
fork and confirm a green run. Unnecessary once the upstream is public.

* * *

## Application keys

`MCP_SESSION_HMAC_KEY` and `MCP_DATA_ENCRYPTION_KEY` protect what the server
keeps in Table Storage. Nothing else in the deployment works like them, so read
this section before touching either.

| Key | Protects | Table |
|---|---|---|
| `MCP_SESSION_HMAC_KEY` | Session lookup. Clients hold a random bearer token; storage holds only its HMAC-SHA256, which is also the row key | `mcpSessions` |
| `MCP_DATA_ENCRYPTION_KEY` | Each session's Microsoft Graph access token, and the MSAL token cache (refresh tokens for every signed-in user), as AES-256-GCM envelopes | `mcpSessions`, `mcpMsalCache` |

Each is 32 random bytes written as 64 hex characters (`openssl rand -hex 32`).
Use two different keys, and a fresh pair per deployment and per environment.

### Startup validation

The container checks both keys before the Functions host starts
(`src/startup/checkKeys.ts`, run by the image's `CMD`). A key that is missing,
empty, the wrong length, or not hex stops the container with a line per bad key:

```
[startup] FATAL: MCP_DATA_ENCRYPTION_KEY env var is not set. ...
[startup] Refusing to start. Generate a key with `openssl rand -hex 32`; ...
```

Surrounding whitespace, such as a trailing newline pasted into Key Vault, is
ignored. Nothing else is: a value with junk after a valid key is rejected
rather than quietly truncated. The messages never include key material.

Releases before this check accepted such a value and used its first 64 hex
characters. If an upgrade is refused for a key that has been working, those 64
characters are the key in use: bind exactly them and every session survives.
Binding a new key instead is a rotation.

In single-revision mode, the default here, a revision whose replicas never
become ready does not take traffic, so the previous revision keeps serving and
the deploy workflow's smoke check fails on the stale `sha`. To see why:

```
az containerapp logs show -n m365-mcp -g rg-m365-mcp --type console --tail 50 | grep '\[startup\]'
```

Before this check existed, a missing key surfaced only at the first sign-in,
after the revision had passed `/health`.

### Storage: Key Vault references

Both keys, and `AZURE_CLIENT_SECRET`, live in Azure Key Vault. The Container
App holds Key Vault references to them, not the values, so the value lives in
one place with access control, versioning, soft delete and an access log, and
`az containerapp secret show` returns a URI. Reading a value takes a data-plane
role on the vault; Contributor on the resource group does not include one.

The Bicep templates set all of this up (`infra/key-vault.bicep`): an RBAC-mode
vault with soft delete and purge protection, the three secrets written from the
template parameters, a user-assigned **runtime identity** (`<app>-runtime`)
holding **Key Vault Secrets User** on the vault, and references resolved through
that identity. It is user-assigned because the app resolves its references
while it is being created, before a system-assigned identity could be granted
anything. The vault name defaults to `kv-` plus a hash of the resource group.

The commands below use:

```
VAULT=$(az keyvault list -g rg-m365-mcp --query "[0].name" -o tsv)   # the deployment's keyVaultName output
IDENTITY=$(az identity show -g rg-m365-mcp -n m365-mcp-runtime --query id -o tsv)
```

An instance set up by hand before the templates did this may bind its
references through the system-assigned identity instead. Use
`IDENTITY=system` there, or move it onto the templates.

**Moving an instance onto Key Vault by hand.** Store the *current* values to
keep everyone signed in; new values are a rotation (below).

```
az role assignment create --assignee-object-id "$(az identity show -g rg-m365-mcp -n m365-mcp-runtime --query principalId -o tsv)" \
  --assignee-principal-type ServicePrincipal \
  --role "Key Vault Secrets User" --scope "$(az keyvault show -n "$VAULT" --query id -o tsv)"

HMAC_URI=$(az keyvault secret set --vault-name "$VAULT" -n mcp-session-hmac-key \
  --value "<current-hmac-key>" --query id -o tsv)
DATA_URI=$(az keyvault secret set --vault-name "$VAULT" -n mcp-data-encryption-key \
  --value "<current-data-key>" --query id -o tsv)
SECRET_URI=$(az keyvault secret set --vault-name "$VAULT" -n azure-client-secret \
  --value "<current-client-secret>" --query id -o tsv)

az containerapp identity assign -n m365-mcp -g rg-m365-mcp --user-assigned "$IDENTITY"
az containerapp secret set -n m365-mcp -g rg-m365-mcp --secrets \
  "mcp-session-hmac-key=keyvaultref:${HMAC_URI},identityref:${IDENTITY}" \
  "mcp-data-encryption-key=keyvaultref:${DATA_URI},identityref:${IDENTITY}" \
  "azure-client-secret=keyvaultref:${SECRET_URI},identityref:${IDENTITY}"

az containerapp update -n m365-mcp -g rg-m365-mcp --revision-suffix "$(date +%Y%m%d%H%M)"
```

`--query id` returns the **versioned** secret URI, and that is deliberate. With
a versionless reference, writing a new version in the vault rotates the key on
whichever revision happens to start next, which signs everyone out at a time
nobody chose. With a versioned reference the key changes only when you change
the reference. The templates bind versioned URIs too.

Two traps:

- **Every Bicep deployment writes its key parameters into the vault** as a new
  version and points the references at it. Deploying with the values already
  in the vault is harmless; deploying with different ones is a rotation. Pass
  the current values (`az keyvault secret show --vault-name "$VAULT" -n <name>
  --query value -o tsv`), never fresh ones, unless you mean to rotate.
- **`az containerapp secret set name=<value>`** with a literal value silently
  turns a reference back into a plain Container App secret.

Confirm what is bound (values are not printed):

```
az containerapp secret list -n m365-mcp -g rg-m365-mcp \
  --query "[?keyVaultUrl!=null].{name:name,keyVaultUrl:keyVaultUrl,identity:identity}" -o table
```

`azure-client-secret`, `mcp-session-hmac-key` and `mcp-data-encryption-key`
should all appear.

Who read them: the vault sends its audit log to the instance's Log Analytics
workspace. Reads by anything other than the runtime identity deserve a look.

```
AzureDiagnostics
| where ResourceProvider == "MICROSOFT.KEYVAULT" and OperationName == "SecretGet"
| project TimeGenerated, identity_claim_oid_g, CallerIPAddress, id_s, ResultSignature
```

### Storage access

The server reaches Table Storage with the same runtime identity, which holds
**Storage Table Data Contributor** on the account and nothing else there. The
app gets `AZURE_STORAGE_TABLE_ENDPOINT` and `AZURE_STORAGE_IDENTITY_CLIENT_ID`
instead of a connection string, and `infra/main.bicep` creates the account
with shared-key access off, so no account key, connection string or key-signed
SAS works against it. `infra/container-app.bicep` grants the role on an account
you bring but cannot change that account's settings; turn shared-key access
off on it yourself (the last step below).

Operators read and purge tables with their own Entra identity
(`--auth-mode login`), which needs the same role on the account:

```
az role assignment create --assignee "<you@example.com>" \
  --role "Storage Table Data Contributor" \
  --scope "$(az storage account show -n stm365mcp -g rg-m365-mcp --query id -o tsv)"
```

**Moving an instance off the connection string.** Order matters: an app still
on the connection string stops working the moment shared-key access goes off.

  1. Deploy a release that reads `AZURE_STORAGE_TABLE_ENDPOINT` (any release carrying `src/services/storageClient.ts`). It keeps using the connection string until the endpoint is set.
  2. Re-run the Bicep, or by hand: assign the runtime identity to the app (`az containerapp identity assign`), grant it Storage Table Data Contributor on the account, and set the two variables:
```
az containerapp update -n m365-mcp -g rg-m365-mcp \
  --set-env-vars "AZURE_STORAGE_TABLE_ENDPOINT=https://stm365mcp.table.core.windows.net" \
  "AZURE_STORAGE_IDENTITY_CLIENT_ID=$(az identity show -g rg-m365-mcp -n m365-mcp-runtime --query clientId -o tsv)" \
  --remove-env-vars AZURE_STORAGE_CONNECTION_STRING \
  --revision-suffix "$(date +%Y%m%d%H%M)"
```
  3. Confirm `/health`, one sign-in and one tool call on the new revision, then drop the old secret: `az containerapp secret remove -n m365-mcp -g rg-m365-mcp --secret-names azure-storage-connection-string`.
  4. Turn shared-key access off and rotate both account keys, since the old connection string sat in the app's secrets and in deployment history:
```
az storage account update -n stm365mcp -g rg-m365-mcp --allow-shared-key-access false
az storage account keys renew -n stm365mcp -g rg-m365-mcp --key primary
az storage account keys renew -n stm365mcp -g rg-m365-mcp --key secondary
```

Sessions survive all four steps: the tables and the application keys are
unchanged.

### Rotation

There is no dual-key window. The server holds one key of each kind, so data
written under the old key cannot be read under the new one, and **rotating
either key signs every user out**. Rotate on suspected compromise, on staff
changes with vault access, or on a scheduled date with notice to users.

What each rotation does:

| | Sessions | Stored Graph access tokens | MSAL cache (refresh tokens) |
|---|---|---|---|
| HMAC key | Every bearer token stops matching its row. Calls return 401 and the user signs in again; the extension prompts at its next start | Unreadable in practice: still decryptable, but nothing can look the row up | Unaffected |
| Data key | Rows are found, but the access token fails to decrypt, so the session is treated as missing: 401, sign in again | Undecryptable | Undecryptable, treated as empty. Silent refresh fails for everyone until they sign in, and the first new sign-in overwrites the row |
| Both | Union of the two | Undecryptable | Undecryptable |

Old rows are not deleted by a rotation. They are harmless, but they cost
something until removed: a request carrying an old bearer token misses the
direct lookup and falls through to a scan of the whole session table before it
returns 401, and after a data-key rotation the admin UI's session list fails to
read storage (it logs the decrypt error and shows only sessions held in that
replica's memory). So purge after every rotation.

Rotating the HMAC key also rotates the desktop extension's update-signing key,
which is derived from it (`src/services/extensionSigning.ts`). Installed
extensions carry the old public key, so they refuse every later update and keep
running the version they have. Users already have to sign in again; tell them to
reinstall the extension from `/install` at the same time, or they stay on that
version for good.

Each replica also holds decrypted sessions in memory. That is why a rotation
must be a new revision: the new replicas start empty, and the old ones are
retired once the new revision is ready.

Procedure, both keys (drop the line for the key you are not rotating):

```
# VAULT and IDENTITY as in "Storage: Key Vault references" above
HMAC_URI=$(az keyvault secret set --vault-name "$VAULT" -n mcp-session-hmac-key \
  --value "$(openssl rand -hex 32)" --query id -o tsv)
DATA_URI=$(az keyvault secret set --vault-name "$VAULT" -n mcp-data-encryption-key \
  --value "$(openssl rand -hex 32)" --query id -o tsv)

az containerapp secret set -n m365-mcp -g rg-m365-mcp --secrets \
  "mcp-session-hmac-key=keyvaultref:${HMAC_URI},identityref:${IDENTITY}" \
  "mcp-data-encryption-key=keyvaultref:${DATA_URI},identityref:${IDENTITY}"

az containerapp update -n m365-mcp -g rg-m365-mcp --revision-suffix "$(date +%Y%m%d%H%M)"

# Once the new revision serves /health and one sign-in works:
infra/scripts/purge-credentials.sh --resource-group rg-m365-mcp --app-name m365-mcp --dry-run
infra/scripts/purge-credentials.sh --resource-group rg-m365-mcp --app-name m365-mcp
```

Until you purge, rollback is possible: point the references back at the
previous secret versions and roll another revision, and the old sessions
work again. After the purge they are gone either way. Once you are satisfied,
disable the previous versions in the vault
(`az keyvault secret set-attributes --id <old-version-uri> --enabled false`).
The next Bicep deployment writes its own parameter values back into the vault,
so update the parameters to the new keys before it runs.

A deployment still on plain Container App secrets rotates the same way with
`--secrets mcp-session-hmac-key="$(openssl rand -hex 32)"` in place of the
references. Moving to Key Vault at the same time costs nothing extra, since the
users are signing in again regardless.

### Emergency revocation

The keys protect stored data; they are not Entra credentials. What you do
depends on what was exposed.

- **A key, but not storage.** Neither key reveals anything on its own. Rotate
  the exposed key and purge, on your own schedule.
- **Storage and the HMAC key.** Session tokens are 32 random bytes and storage
  holds only their HMAC, so the rows cannot be turned back into bearer tokens.
  Rotate the HMAC key and purge so no stolen row is ever matched again.
- **Storage and the data key.** Treat this as an incident. The attacker can
  decrypt every stored Graph access token (valid for about an hour) and the
  MSAL cache, which holds a refresh token for every signed-in user. Rotating the
  data key stops the *server* from using those tokens; it does nothing to the
  copies already taken. In this order:
  1. Rotate both keys in one revision and purge (procedure above). The
     server's own hold on every token ends.
  2. **Revoke sessions in Entra for every user** of the app ([kill
     switch](incident-response.md#kill-switch-ordered-by-speed), step 2).
     This is what invalidates the stolen refresh tokens.
  3. Rotate `AZURE_CLIENT_SECRET` and delete the old one. Refresh tokens issued
     to this app can only be redeemed with its client credentials, which sit in
     the same vault as the keys, so assume they went together.
  4. Read the application audit log and Entra sign-in logs for the exposure
     window.
- **The vault itself, or the app's runtime identity.** Both keys and
  `AZURE_CLIENT_SECRET`, and with the identity also read and write on every
  table: do all of the above, and review the vault's and the storage account's
  role assignments before writing new versions into the vault.

**A key that is lost** (secret deleted or disabled in the vault) is not an
outage straight away: running replicas already hold the value. But the next
revision, and any replica that restarts, cannot resolve the reference and will
not start. Recover it first: `az keyvault secret recover --vault-name <vault>
-n <name>` while it is in soft delete, or re-enable the version. If it cannot be
recovered, everything it protected is lost; generate a new key, which is a
rotation with the same effect on users.

* * *

## Users

### Adding a user

Nothing to do server-side. Any enabled, licensed member of the tenant installs
the extension from `https://your-mcp-host.example.com/install` and signs in. To
restrict who can sign in at all, require assignment on the enterprise
application in Entra and assign users or groups. To restrict what a signed-in
user can reach, use User Management in the admin UI: disable services per user,
or disable mail indexing for a user.

### Removing a user

The application has no admin action that revokes one user's session; only the
user's own logout deletes their sessions. Remove access in Entra:

  1. Disable or delete the user, and **Revoke sessions** on the user object. Their refresh token stops working; tool calls fail as soon as the current access token expires (about an hour).
  2. Optionally remove them from the enterprise application's assignment.
  3. Their session row lingers until the 30-day absolute cap and is harmless; `infra/scripts/purge-credentials.sh` removes every session and the MSAL cache if you need it gone now.

* * *

## Kill switch and incident response

The kill switch, ordered by speed, and what to do around it (detection sources,
triage, evidence to preserve before the kill switch destroys it, who to notify,
and the post-incident rotation list) are in
[`incident-response.md`](incident-response.md). In an incident, start there.

* * *

## Uninstall and teardown

  1. Pin the instance (`gh variable delete AUTO_UPDATE -R <fork>`) so nothing rolls mid-teardown.
  2. Tell users; the extension will report "Session expired" and can be removed from Claude Desktop.
  3. Export the audit log if the record is needed. The authoritative copy is `M365McpAudit_CL` in the Log Analytics workspace, which step 4 deletes; a SIEM that already ingests it keeps its own copy.
  4. `az group delete -n rg-m365-mcp`: Container App, environment, ACR, storage (every session, cache and audit row), the Log Analytics workspace (including the audit table) and the Key Vault go together. The vault has purge protection, so it and its secrets stay recoverable in soft delete for 90 days and its name cannot be reused until then; that is intended, since the data key in it is what decrypts any copy of the tables.
  5. Delete the app registration in Entra, or at least the client secret and the consent grants; every refresh token the instance held becomes unusable.
  6. Delete the fork, or leave it pinned as a record.

The server never stored tenant content, only tokens, policy and audit rows,
all of which lived in the deleted storage account.
