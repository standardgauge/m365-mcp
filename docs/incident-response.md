# Incident response

What the operator of an instance does when something looks wrong: a report
arrives, the audit log shows a user nobody recognises, a secret turns up where
it should not be. It covers where the signals come from, how to contain an
incident with the kill switch, who to tell, what to keep before it is gone, and
what to rotate afterwards.

It is written for the people who run an instance in their own Azure
subscription and Entra tenant. The project maintainers have no access to your
instance and cannot act on it for you; [`SECURITY.md`](../SECURITY.md) covers
what they do with a report about the code.

Commands use the placeholder names from the [operations
runbook](operations-runbook.md): Container App `m365-mcp`, resource group
`rg-m365-mcp`, storage account `stm365mcp`. Swap in your own.

## Before you need it

Write these down now, with your deployment's own notes, not in this repository:

- Who can act in **Entra**: disabling the enterprise application and deleting a
  client secret need Cloud Application Administrator or higher. Revoking
  sessions depends on who the user is: User Administrator is enough for a
  non-admin user, but a user who holds any Entra admin role needs Privileged
  Authentication Administrator or Global Administrator. Operators of this
  instance are usually in the second group, so the operator-compromise case
  below needs one of those two roles on call, not only User Administrator
  ([revoke access](https://learn.microsoft.com/en-us/entra/identity/users/users-revoke-access),
  [privileged roles](https://learn.microsoft.com/en-us/entra/identity/role-based-access-control/privileged-roles-permissions)).
- Who can act in **Azure** (Container App secrets and revisions, the storage
  account, Key Vault). Contributor on the resource group or higher.
- The instance's application (client) ID, its Container App outbound IP
  addresses (`az containerapp show -n m365-mcp -g rg-m365-mcp --query
  properties.outboundIpAddresses`), and where the Key Vault is.
- Who in your organisation decides on notifying users, regulators and
  customers.

If one person holds both the Entra and the Azure role, the kill switch takes
minutes. If they are two people in two teams, find out how to reach both out of
hours before the first incident, not during it.

Watch this repository for security advisories (Watch, Custom, Security alerts)
so a published fix reaches you. A pinned instance (`AUTO_UPDATE` unset) receives
nothing until you sync it.

## Detection sources

| Source | What to look for | Where |
|---|---|---|
| Application audit log | A user, device label or client IP you do not recognise; calls at hours the user does not work; a burst of denials (an agent probing deny lists); sends or writes the user did not ask for | `M365McpAudit_CL` in the instance's Log Analytics workspace, the authoritative record ([runbook](operations-runbook.md#audit-trail-in-log-analytics)); the admin UI's Audit Log and the `auditLog` table hold a working copy ([runbook](operations-runbook.md#application-audit-log)) |
| Entra sign-in logs, non-interactive | Refresh-token redemptions for the app from an address that is **not** one of the Container App's outbound IPs. Redeeming a refresh token for this app needs its client secret, so a redemption from elsewhere means a refresh token and the client secret are both out | Entra, Sign-in logs, Non-interactive user sign-ins, filtered to the application ID |
| Entra sign-in logs, interactive | Sign-ins to the app from unexpected locations or devices; a user signing in who should not have access | Same, Interactive user sign-ins |
| Entra audit logs | A client secret or certificate added to the app registration that you did not add; new owners; new API permissions or consent grants | Entra, Audit logs, filtered to the application |
| Azure Activity Log | Secret reads on the Container App (`listSecrets`), storage key listing (`listKeys`), new revisions or role assignments nobody made | The resource group's Activity log |
| Container logs | `Silent token refresh FAILED` for many users at once; decrypt errors; `[startup] FATAL`; a 401 spike | Log Analytics ([runbook](operations-runbook.md#log-access)) |
| `/health` | A `sha` that is not a commit you deployed | `curl -fsS https://<host>/health` |
| Deploy fork | Pushes to `main` or deploy runs you did not trigger; changed repository secrets or collaborators | The fork's Actions history and audit log |
| Microsoft Graph activity logs, Purview audit | Graph calls under the app's ID, mailbox access, if your tenant's licensing provides them and they are enabled | Entra diagnostic settings; Purview |
| Reports | A user, your security team, or a maintainer advisory | Wherever your organisation takes them |

The audit log and the Entra logs answer different questions. The audit log says
what the server did on a user's behalf. The Entra logs say who obtained tokens
for the app, including anyone who bypassed the server entirely with a stolen
refresh token and the client secret. An incident involving the client secret is
only visible in the second.

## Triage

Decide which case you are in. It sets which kill-switch steps you need.

| Case | Contain with | Then |
|---|---|---|
| **Vulnerability report, no sign of exploitation** | Nothing yet | Read the audit and Entra logs for the indicators the report describes. Apply the fix when it ships, or pin and take the mitigation the advisory gives. |
| **One user's session token stolen** (lost laptop, token in a log or a backup) | Disable the user in Entra and revoke their sessions (step 2), then rotate the HMAC key (step 3; that key alone is enough here) | See the note below on why revoking alone is not enough. |
| **An agent key disclosed** (in a repository, a log, a chat, on a lost machine) | Revoke the key ([A disclosed agent key](#a-disclosed-agent-key)) | Read its audit rows. Nothing else needs rotating unless they show use you cannot account for. |
| **Activity under one user that the user did not do** | As above, and read that user's audit rows and Graph activity for the window | Check the user's sent items and drafts; ask whether their MCP client had a prompt-injected session. |
| **Container App secrets exposed, or storage plus the data key** | Steps 1, 2, 3 and 5, in that order | The full rotation list below. |
| **Code you did not intend is running** (unexpected `sha`, compromised fork or upstream) | Pin (`gh variable delete AUTO_UPDATE -R <fork>`), stop traffic (step 6), roll back to a known-good image ([runbook](operations-runbook.md#rollback)) | That code ran with every secret in the Container App. Treat it as the row above. |
| **Azure or Entra account of an operator compromised** | Your organisation's own account-compromise process first | Then treat the instance's secrets as exposed. |

**A stolen session token outlives an Entra revocation.** Revoking a user's
sessions in Entra invalidates their refresh token, and the stolen session token
stops working within the hour. But every session for a user draws on one shared
MSAL account, and a failed refresh keeps the session row so that it can recover.
When the user signs in again, the stolen session row recovers with them, and
keeps working until its 30-day absolute cap. There is no admin action that
deletes one user's sessions, so the session row has to go another way: keep the
user disabled until the cap passes, or roll the HMAC key, which signs everyone
out.

## A disclosed agent key

An [agent key](agent-api-keys.md) acts as the user who minted it, within the
key's own policy. A disclosed key is a narrower case than a stolen session
token: a revoked key is refused at its own row, so the owner signing in again
does not bring it back, and the owner's other sessions are untouched. Use the kill switch
below only if the review in step 2 finds more than the key.

1. **Revoke it.** The owner under **My Settings → Agent Keys**, or a Global
   Administrator under **Admin → Agent Keys**. The key row is read on every
   request, so the next request on any replica is refused; the documented
   bound is 30 seconds ([how fast a revocation takes
   effect](agent-api-keys.md#how-fast-a-revocation-takes-effect)). Do this
   before investigating, even if the disclosure might be harmless. A
   replacement takes a minute; a key left live while you find out does not
   come back.
2. **Review what was done under it.** Every row the key produced carries its
   device label, `agent-key:<label>#<keyId>`, and the rows for changes to it
   name it in `TargetResource` as `key:<keyId>`. The key id is shown in both Agent Keys tables.
   Match on the id, since an owner can rename a key:

   ```
   M365McpAudit_CL
   | where DeviceLabel endswith "#<keyId>" or TargetResource startswith "key:<keyId>"
   | project TimeGenerated, Operation, TargetResource, Result, Reason, Source, ClientIp, Before, After
   | order by TimeGenerated asc
   ```

   Look for a `ClientIp` the app does not run from, calls at hours the app
   does not run, operations the app does not make, any write, and bursts of
   `denied` rows, which are someone probing what the key may do. Calls after
   the revoke show as `auth.agent_key` denied with reason `key revoked`: they
   prove the copy was in use, so keep them. The Entra sign-in logs do not help
   here. A key never reaches Entra; the server redeems the owner's refresh
   token from its own outbound addresses whoever presents the key.

   The `policy.agent_key.update` and `policy.deny_list.agent_key.*` rows show
   the key's policy over time; what it could reach at the time is the policy
   in force then, not now.

   The query only sees the table's **interactive** retention
   (`retentionInDays`). `M365McpAudit_CL` follows the workspace's 90 days
   unless it was given its own
   ([runbook](operations-runbook.md#audit-trail-in-log-analytics)), and a key
   can live up to the tenant maximum, 365 days by default. Compare the key's
   creation date in the Agent Keys table with the oldest row returned. If the
   key is older than the interactive window, cover the gap from, in order:

   - **Long-term retention, if the table has it.** Rows past `retentionInDays`
     but inside `totalRetentionInDays` are kept but not returned by the query
     above. Check with `az monitor log-analytics workspace table show -g
     rg-m365-mcp --workspace-name m365-mcp-logs -n M365McpAudit_CL --query
     "{interactive:retentionInDays,total:totalRetentionInDays}"`. If total
     exceeds interactive, run a search job over the older window. It writes
     the matching rows to a new `_SRCH` table you then query like any other:

     ```
     az monitor log-analytics workspace table search-job create \
       -g rg-m365-mcp --workspace-name m365-mcp-logs \
       -n M365McpAudit_<keyId-without-dashes>_SRCH \
       --search-query 'M365McpAudit_CL | where DeviceLabel endswith "#<keyId>" or TargetResource startswith "key:<keyId>"' \
       --start-search-time "<key created, UTC>" \
       --end-search-time "<start of interactive window, UTC>"
     ```

     Leave `--limit` off. It caps the rows the job writes, and a busy or abused
     key can pass any small figure, so a cap silently drops the evidence this
     step is for. Without it the job stops at the service maximum of 100
     million rows.

     The job runs asynchronously and rows appear in the `_SRCH` table while it
     is still running, so a query against it is not the answer until the job
     has finished. `provisioningState` alone cannot tell you that: it only
     ever reads `Updating`, `InProgress`, `Succeeded` or `Deleting`, and
     completion is reported separately as `resultStatistics.progress`. Poll
     both:

     ```
     az monitor log-analytics workspace table show \
       -g rg-m365-mcp --workspace-name m365-mcp-logs \
       -n M365McpAudit_<keyId-without-dashes>_SRCH \
       --query "{state:provisioningState,progress:resultStatistics.progress,ingested:resultStatistics.ingestedRecords,limit:searchResults.limit}"
     ```

     The table is complete only when `state` is `Succeeded` **and**
     `progress` is 100. `Updating` or `InProgress` means wait. A job that has
     stopped with `progress` under 100, or has run for 24 hours without
     reaching it, hit the 100-million-row maximum or the timeout: record the
     table as incomplete and split the window into shorter search jobs. An
     empty `limit` only shows no cap was requested; it is not evidence the
     job finished, so don't read it as one.

     Once complete, record `ingested` and the row count
     (`M365McpAudit_<keyId-without-dashes>_SRCH | count`) with the window it
     covers. The two should agree; if they don't, treat the table as
     incomplete.

     A search job takes one table and a filtering subset of KQL (`where`,
     `extend`, `project`, no `order by` or `summarize`), runs for up to 24
     hours, and is billed per GB scanned
     ([search jobs](https://learn.microsoft.com/en-us/azure/azure-monitor/logs/search-jobs)).
     Restoring the table for the window is the alternative for a large review
     ([retention](https://learn.microsoft.com/en-us/azure/azure-monitor/logs/data-retention-configure#analytics-long-term-and-total-retention)).
   - **An export of the table to a SIEM or archive,** if the tenant runs one.
   - **The storage copy,** the `auditLog` table, which keeps rows for
     `AUDIT_LOG_RETENTION_DAYS` (365 by default) but is editable by anyone
     with the storage key, so it is weaker evidence.

   Say in the record which part of the key's life was reviewed, from which
   source, and which was not. To stop the gap opening at all, set the table's
   **interactive** retention to at least the tenant's `maxKeyLifetimeDays`,
   or lower the maximum to the interactive retention you keep. Total
   retention alone keeps the rows but leaves the review behind a search job.
3. **Rotate.** Mint a replacement with the same or a narrower policy, put it
   where the app reads it, and check the app's next calls appear under the new
   key id. Fix how the old one leaked first, or the new one follows it.
   Removing the old value from where it leaked is clean-up, not containment:
   once revoked it opens nothing.

If the review finds writes, sends or reads nobody can account for, it is now
**Activity under one user that the user did not do** in the triage table, with
the key's policy as the bound on what was reachable. Notify as for that case:
the owner, and the people below whose decision a read of their data is.

## Kill switch, ordered by speed

Each step stands alone. With the client secret or the data key exposed, do 1, 2,
3 and 5. When in doubt, do 1 and 3 first: they take minutes and cut both the
Entra side and the server's own hold on tokens.

1. **Disable the enterprise application** in Entra: Enterprise applications,
   the app, Properties, "Enabled for users to sign in?" to No. New sign-ins and
   refresh-token redemptions stop at once. Access tokens already issued keep
   working until they expire, roughly an hour.
2. **Revoke sessions** in Entra for the affected users, or for every user of the
   app. This invalidates their refresh tokens, including copies taken from
   storage. With step 1, nobody obtains new Graph access once current access
   tokens expire.
   If an affected user holds an Entra admin role, this step needs Privileged
   Authentication Administrator or Global Administrator ([Before you need
   it](#before-you-need-it)).
3. **Rotate both application keys** in one new revision ([Application
   keys](operations-runbook.md#rotation)). Every stored session and the MSAL
   cache become undecryptable, every client is signed out, and the new replicas
   start with empty memory. The server's own hold on tokens ends regardless of
   Entra.
4. **Purge the credential tables**: `infra/scripts/purge-credentials.sh
   --resource-group rg-m365-mcp --app-name m365-mcp`, with `--dry-run` first.
   Same effect on storage as step 3, with no key change. Replicas re-check a
   cached session against storage at most every 30 seconds and drop it once its
   row is gone, so purged sessions stop working everywhere within 30 seconds
   ([threat model](threat-model.md) row 3.3). If storage is unreachable, a
   replica keeps serving a cached session for up to 5 minutes. To end that
   window at once, roll a new revision afterwards (`az containerapp update -n
   m365-mcp -g rg-m365-mcp --revision-suffix "$(date +%Y%m%d%H%M)"`).
5. **Delete the client secret** on the app registration. The server, and anyone
   holding a copy of the secret, can no longer redeem codes or refresh tokens.
   The instance cannot sign anyone in until you add a new one.
6. **Stop traffic**: `az containerapp ingress disable -n m365-mcp -g
   rg-m365-mcp`, or scale to zero. Prefer these to deleting the app or the
   resource group, which destroys the evidence below.
7. **Stop the index sync loop**, where a deployment runs one: set the
   firm-wide switch in `IndexSyncControl` to `stopped` ([index sync
   loop](index-sync.md#the-firm-wide-off-switch)). It stops at its next step.
   To end every index grant as well, disable the grant registration's
   enterprise application, as in step 1.

Steps 3 and 4 delete or orphan the session rows, and step 1 shuts admins out of
the admin UI within the hour. If the incident is not actively in progress, take
the evidence first. If it is, contain first and take what survives.

## The search index

Only for a deployment with `MCP_INDEX_GRANTS_ENABLED=true`
([search index console](index-console.md)). Each step stands alone.

1. **Suspend syncing** in the admin console (Search Index, Suspend syncing).
   The sync copy refuses every read from its next check, and every grant is
   kept, so nobody has to opt in again. Use it first for a suspected
   compromise of the sync copy or the index.
2. **End all** in the same section. Every grant is ended in this server's
   record, every chosen site is removed, and the index is asked to empty and
   stop everything. Nothing returns until people opt in again and sites are
   picked again. If the console shows the clear as "not cleared yet", the
   index hasn't recorded it: nothing is searched or synced meanwhile, and it
   is tried again every minute.
3. **Disable the grant registration's** enterprise application in Entra. Every
   grant's next refresh fails, whatever this server's storage still holds.
4. **Remove the sync copy identity's site grants** at the sites, or delete the
   identity. A token already taken from it can't be revoked and works for up
   to 24 hours.
5. **Rotate `MCP_INDEX_GRANT_KEY`.** Every stored grant becomes unreadable.
6. **Revoke a system's webhook credential** under Search Index, Other systems,
   when one is suspected ([index changes webhook](index-changes.md)). Its next
   call is refused. Turning `MCP_INDEX_CHANGES_ENABLED` off refuses every one.

Turning `MCP_INDEX_GRANTS_ENABLED` off stops the sync copy and ends every
grant and chosen site on this side when the answering copy next starts
([search index console](index-console.md#suspend-and-end-all)). The index
isn't told, so do step 2 first when the index should also empty
everything. After restoring this server's storage from a backup, look for the
`ALERT clear not recorded by the index` lines from before the restore and ask
an administrator to repeat each clear they name.

## Chosen sites

Where [chosen sites](index-sites.md) are on, the sync copy's managed identity
reads the picked sites with an application permission. Its tokens can't be
revoked and last up to 24 hours, so containment happens at the sites and on
the identity, not in Entra's sign-in controls:

1. **Stop the reads.** Set `MCP_SITE_INDEX_ENABLED` to `false` on the sync app.
   Every chosen-site read stops at its next operation. This stops this server
   and nothing holding a stolen token.
2. **Remove every site grant**, with your own sign-in:
   `node scripts/site-identity.js remove-all --identity <client id>`
   ([the script](site-identity-script.md)). A stolen token then opens nothing
   it opened before. Remove by hand any site the script says it couldn't check.
3. **Take `Sites.Selected` off the identity**, or delete the identity, if the
   identity itself is suspect.
4. **Audit** before turning it back on, and treat the picked sites as read for
   the 24 hours before step 2.

If the tripwire tripped, see [When the tripwire
trips](index-sites.md#when-the-tripwire-trips).

## Evidence to preserve

Record every action you take with a UTC timestamp as you go. Keep exports out of
the instance's own storage account and away from anyone whose access is in
question.

| What | Why it is at risk | How |
|---|---|---|
| Audit rows for the window | The `M365McpAudit_CL` table is append-only to the server and survives key rotation and purges, but Log Analytics retention (90 days by default) still ages it out. The storage copy is weaker: retention deletes rows past `AUDIT_LOG_RETENTION_DAYS`, and anyone with the storage key can edit them | Query `M365McpAudit_CL` for the window and export the results ([runbook](operations-runbook.md#audit-trail-in-log-analytics)); this needs no admin session, so it still works after step 1 or 3. For the storage copy, export through the admin UI or `/api/manage/audit-log?startDate=…&endDate=…&format=csv` ([runbook](operations-runbook.md#audit-log-retention)). The API needs a live admin session; once step 1 or 3 has run, read the table directly: `az storage entity query --account-name stm365mcp --table-name auditLog --auth-mode login --filter "Timestamp ge datetime'<start>'"`. Raise the retention window, or set it to `0`, until the incident is closed. |
| Who had sessions, from which device | Steps 3 and 4 delete or orphan the rows | Copy the non-secret columns only: `az storage entity query --account-name stm365mcp --table-name mcpSessions --auth-mode login --select email,userId,deviceLabel,sessionCreatedAt,sessionAbsoluteCreatedAt,Timestamp`. Do not copy the ciphertext columns; a copy of the envelopes is a second thing to protect. |
| Entra sign-in and audit logs | Entra keeps them 30 days with a P1 or P2 licence and 7 without, unless a diagnostic setting already sends them to a workspace | Download for the window, filtered to the application ID, interactive and non-interactive. |
| Container logs | Log Analytics retention, 90 days by default | Export the query results for the window ([runbook](operations-runbook.md#logs-via-azure-portal)). |
| Azure Activity Log | 90 days | Export for the resource group and the Key Vault. |
| What was running | A rollback or redeploy replaces it | The `/health` body, the revision list with images ([runbook](operations-runbook.md#revision-history)), the image digests in the registry, and the fork's commit history and Actions runs. |
| Key Vault access log | Only exists if diagnostic settings were enabled | Export it if it exists; if it does not, note that in the record. |

## Who to notify

- **Your own security function**, at once. They own the incident; this page is
  the instance-specific part of their process.
- **Whoever holds the other half of the kill switch**: the Entra administrator
  or the Azure owner, whichever you are not.
- **Affected users.** After step 3 every user is signed out and the extension
  reports an expired session; tell them before they open tickets. They sign in
  again from `https://<host>/install` once the application is re-enabled. If
  their access was used, ask them to check sent items, drafts, calendar
  responses and shared files for the window.
- **Your privacy or legal function**, if a user's delegated access may have
  been used by someone else. Mail, files and calendar content reachable by that
  user may have been read, which can start notification clocks under your
  obligations. That decision is theirs, and the clock can run from discovery,
  so tell them early rather than once the investigation is complete.
- **The project maintainers**, privately through [`SECURITY.md`](../SECURITY.md),
  if the cause is or might be in this code, its container or its templates.
  Not for incidents whose cause is local, such as a leaked secret. Never in a
  public issue.
- **Microsoft**, through [MSRC](https://msrc.microsoft.com/report), if Entra ID
  or Graph behaved differently from how they document it.

## Post-incident rotation

Rotate everything the exposure could have reached. With Container App secrets
or the runtime exposed, that is the whole list: they sit side by side.

| Credential | How | Notes |
|---|---|---|
| `AZURE_CLIENT_SECRET` | [Runbook](operations-runbook.md#azure_client_secret-recommended-every-12-months) | Delete the old secret, not just add a new one. Then remove any other secret or certificate on the registration you did not create. |
| `MCP_SESSION_HMAC_KEY`, `MCP_DATA_ENCRYPTION_KEY` | [Runbook](operations-runbook.md#rotation) | Both, in one revision, then purge. Disable the previous versions in Key Vault. |
| Storage account keys | `az storage account keys renew -g rg-m365-mcp -n stm365mcp --key secondary`, point `azure-storage-connection-string` at the secondary key and roll a revision, then renew the primary | Both keys: the connection string could have held either. |
| Entra refresh tokens | Revoke sessions for every user of the app (kill switch step 2) | The only thing that invalidates refresh tokens already copied out of storage. |
| `AZURE_CREDENTIALS` (deploy principal) | [Runbook](operations-runbook.md#azure_credentials-deploy-service-principal) | Also review the principal's role assignments. |
| Sync token and any other fork secret | Mint new, `gh secret set` on the fork, revoke the old | Plus the fork's collaborators and deploy keys. |
| Users' client session tokens | Invalidated by the HMAC key rotation | Users reinstall from `/install`. |
| Agent keys | Invalidated by the HMAC key rotation: a key is looked up by its HMAC, so every key, the deploy smoke key included, stops matching | Owners mint replacements ([agent keys](agent-api-keys.md#if-a-key-may-have-been-disclosed)); the administrator re-mints the smoke key and runs `gh secret set SMOKE_AGENT_KEY`. Revoke the old rows too, so the tables stop listing them as live; they can never match again either way. |

Then review what an attacker could have changed rather than read: the app
registration's owners, permissions and consent grants; role assignments on the
resource group and the Key Vault; the admin policy (services, deny lists,
allowed sites, mail settings), which is not audited when changed; and the images
in the registry.

## Recovery

1. Confirm `/health` serves the commit you expect.
2. Re-enable the enterprise application, or re-enable ingress.
3. Sign in once and make one tool call per enabled service.
4. Tell users to reinstall.
5. Restore the audit retention window you raised.

Afterwards, write up the timeline, cause and changes in your own records. If the
cause was in this code, or exposed a gap the [threat model](threat-model.md)
does not list, say so in your report to the maintainers so the threat model can
be updated.
