# Threat model

This document says what the M365 MCP server protects, where its trust boundaries
are, what can go wrong at each one, what the code does about it today, and where
it falls short. It is written for two readers: a security reviewer deciding
whether to let an instance into their tenant, and a penetration tester deciding
what to test first.

It describes the code, not any particular deployment. Every instance runs in its
operator's own Azure subscription and Entra tenant, so the operator's own
controls (Conditional Access, Azure RBAC, network policy, Defender) sit on top of
what is described here and are not assumed.

**Baseline.** Reviewed against `main` at commit `e3326b4`. Code references name
files and functions rather than line numbers, so they survive edits.

**Method.** STRIDE (Spoofing, Tampering, Repudiation, Information disclosure,
Denial of service, Elevation of privilege) applied per area. Each threat row
gives the current mitigation and, where one exists, a gap. Gaps carry a stable
identifier (`G1`, `G2`, ...) that the project's tracker references; the
[gap register](#gap-register) lists them in one place.

**Severity.** *High*: exploitable by someone outside the tenant, or yields
another user's Graph access, without needing operator access. *Medium*: needs a
foothold first (a stolen token, storage write, a prompt-injected agent, an
Azure role), or weakens a control a reviewer would rely on. *Low*:
defence in depth, accuracy of a documented claim, or bounded nuisance.

---

## Contents

- [System overview](#system-overview)
- [Assets](#assets)
- [Actors](#actors)
- [Trust boundaries](#trust-boundaries)
- [Assumptions](#assumptions)
- [1. Delegated OAuth and consent](#1-delegated-oauth-and-consent)
- [2. Token cache and credential envelopes](#2-token-cache-and-credential-envelopes)
- [3. MCP session state](#3-mcp-session-state)
- [4. Client install and update](#4-client-install-and-update)
- [5. Tenant isolation](#5-tenant-isolation)
- [6. Table Storage](#6-table-storage)
- [7. Admin surface](#7-admin-surface)
- [8. Audit log](#8-audit-log)
- [9. Prompt and tool abuse, confused-deputy paths](#9-prompt-and-tool-abuse-confused-deputy-paths)
- [10. Availability](#10-availability)
- [11. Supply chain and deployment](#11-supply-chain-and-deployment)
- [12. Text extraction from untrusted files](#12-text-extraction-from-untrusted-files)
- [13. The Work IQ probe](#13-the-work-iq-probe)
- [14. Index batch read and check](#14-index-batch-read-and-check)
- [15. Search by meaning](#15-search-by-meaning)
- [16. The sync-only copy](#16-the-sync-only-copy)
- [17. The index change feed](#17-the-index-change-feed)
- [18. Index grants](#18-index-grants)
- [19. The search index console](#19-the-search-index-console)
- [20. The index sync loop](#20-the-index-sync-loop)
- [21. Chosen sites](#21-chosen-sites)
- [22. The index changes webhook](#22-the-index-changes-webhook)
- [Proposals reviewed, not built](#proposals-reviewed-not-built)
- [Gap register](#gap-register)
- [Penetration test scope](#penetration-test-scope)
- [Keeping this document current](#keeping-this-document-current)

---

## System overview

```
 User device                                   Operator's Azure subscription
 ┌──────────────────────────────┐               ┌──────────────────────────────────────┐
 │ MCP client + model           │               │ Container App (Functions host, Node) │
 │   │ stdio                    │  TB1 HTTPS    │  /api/mcp        JSON-RPC tools      │
 │ shim / desktop extension ────┼──────────────▶│  /api/auth/*     OAuth, install poll │
 │   holds session token        │  bearer token │  /api/<service>  REST tool routes    │
 │   reads local files on ask   │               │  /api/manage/*   admin API           │
 │                              │  TB2 HTTPS    │  /  (catch-all)  admin SPA           │
 │ Browser ─────────────────────┼──────────────▶│  /install*, /api/extension-*         │
 │   mcp_session cookie         │  cookie       │      │ in-memory session cache       │
 └──────────────────────────────┘               │      │                               │
            ▲  TB7 installers, shim and         │  TB5 │ Entra token, runtime identity │
            │  extension code served by the     │      ▼                               │
            │  instance                         │  Table Storage: sessions, MSAL cache,│
            └───────────────────────────────────┤  install nonces, policy, audit       │
                                                │                                      │
   TB6 Azure control plane: RG roles, secrets,  │  Key Vault, by reference: client     │
       deploy principal, fork sync  ───────────▶│  secret, HMAC key, DEK               │
                                                └──────┬──────────────────────┬────────┘
                                                  TB3  │ OAuth (confidential) │ TB4 delegated
                                                       ▼                      ▼ access token
                                                 Entra ID (one tenant)   Microsoft Graph
                                                                          │
                                       TB8 tenant content (mail, files, ◀─┘
                                           events) returned to the model
```

The server is one HTTP service. A user signs in once through Entra with the
authorization-code flow. The server keeps the resulting refresh token in an
encrypted MSAL cache, mints its own random session token, stores only an HMAC of
that token, and hands the token to the user's MCP client through the install
flow. Every later call presents the session token; the server looks up the
session, obtains a fresh delegated access token for that user, applies its own
policy (services, read-only, site allow-list, deny lists, draft enforcement),
calls Graph, and returns the result to the model.

It holds **delegated** permissions only. It never stores mail, file or event
content; it stores credentials, policy and audit rows.

---

## Assets

| ID | Asset | Where it lives | Why it matters |
|---|---|---|---|
| A1 | Refresh tokens for every signed-in user | `mcpMsalCache`, one AES-GCM envelope per account ([`tableStorage.ts`](../src/services/tableStorage.ts) `saveMsalCachePartition`) | Delegated Graph access to everything each user can reach, for up to 90 days, independent of this server's session lifetime. The highest-value thing the server holds. |
| A2 | Graph access tokens | `mcpSessions` per-session envelope; replica memory | Roughly an hour of the user's delegated access. |
| A3 | Session tokens | Client keychain, DPAPI blob or libsecret (a 0600 file where none is available); HMAC only in `mcpSessions`; for up to 5 minutes during install, an envelope in `mcpInstallNonces` | Bearer credential for the server, valid up to 30 days. Whoever holds it acts as the user through every tool. |
| A4 | Entra client secret | Key Vault; the Container App holds a reference | With a refresh token, redeems new access tokens; with an authorization code, completes sign-in. |
| A5 | `MCP_SESSION_HMAC_KEY`, `MCP_DATA_ENCRYPTION_KEY` | Key Vault; the Container App holds references | Turn a storage copy into usable credentials (DEK), or let an attacker mint a row that matches a token they chose (HMAC key). |
| A6 | Storage data access | The app's runtime identity (Storage Table Data Contributor). Account keys exist but shared-key auth is off | Full read and write on every table, including policy and audit. The sync copy's storage identity (A22) holds a table-scoped part of it. |
| A7 | Policy state | `GlobalDenyList`, `UserDenyList`, `serviceSettings`, `allowedSites`, `EmailOutputModePolicy`, `OutboundPolicy`, user overrides and mail settings | What AI is allowed to touch. Tampering silently widens access. |
| A8 | Audit log | `auditLog` table | The record of what each user's agent did and what was refused. |
| A9 | Tenant content in transit | Graph responses, tool results, model context | Not stored by the server, but passes through it and into a third-party model. |
| A10 | User profile data | `mcpSessions` (display name, email, object ID, tenant ID), audit rows | Personal data under the operator's privacy obligations. |
| A11 | Client-side code | Installers, shim and desktop extension served by the instance | Runs on every user's machine with that user's privileges. |
| A12 | Deployment credentials | Fork repository secrets, deploy principal | Push a new image to the instance. |
| A13 | Agent API keys | Client-side wherever the owner put them (a secret store, a CI variable); HMAC only in `agentKeys`, bound to a `client` session row in `mcpSessions` | A bearer credential narrower than its owner's session, valid until the expiry its owner chose, at most the tenant's maximum (365 days by default). Whoever holds it acts as the owner within the key's policy ([agent API keys](agent-api-keys.md)). |
| A14 | Settings snapshots | A write-once Blob container in a storage account of its own, one JSON copy of A7 per change and about one an hour ([settings backup](settings-backup.md)) | The way back from a lost or tampered policy. They also hold what A7 holds: user object ids, the names on deny entries, folder, mailbox and site paths, sensitivity label ids. No tokens, keys, sessions or message content. |
| A15 | The sync copy's managed identity | A user-assigned identity, `<appName>-sync`, attached only to the sync-only Container App when a deployment turns that copy on ([sync-only copy](sync-copy.md)). With chosen sites on, an administrator grants it Graph's `Sites.Selected` and the read role on each picked site, outside the templates ([chosen sites](index-sites.md)) | The templates grant it nothing. Whatever a deployment later grants it is reach that needs no person's sign-in, so it must never be attached to anything that answers people. With chosen sites on, its token reads the picked sites for up to 24 hours from anywhere and can't be revoked. |
| A16 | Change feed cursors | `IndexChangeCursors`, one row per handle, the Graph delta link in an AES-GCM envelope under the grant key (A18), bound to the grant, handle, source, owner and parent ([index change feed](index-change-feed.md)). Only when `MCP_CHANGE_FEED_ENABLED` is on | A delta link plus the owner's token reads that folder's or drive's changes. Without the token it reads nothing. |
| A17 | Policy revision | `IndexPolicyRevision`, one counter and a digest of the environment's default deny entries. Only when the feed is on | Tells an index that rules changed. Held back, an index keeps what a new rule refuses until its own recheck deadline. |
| A18 | Index grants and the grant key | `IndexGrants`, one row per opted-in person: the refresh token of the grant registration (A19), in an AES-GCM envelope under `MCP_INDEX_GRANT_KEY` with the owner, lifetime, anchor and opt-in number bound in ([index grants](index-grants.md)). The key is not either session store key. Only when `MCP_INDEX_GRANTS_ENABLED` is on | With the key, a row reads that person's mail, read-only, until the grant ends or Entra revokes the token. Every opted-in person's, with the whole table. |
| A19 | The grant registration | A second Entra app registration, delegated `Mail.Read` only, whose client secret only the copies that create and use grants hold | Its permissions bound what every grant can do. Consented wider, every grant would carry the wider scope; the server refuses such a token (row 18.2). |
| A21 | The tripwire record | `IndexSiteTripwire`, the tripwire's trip and last pass ([chosen sites](index-sites.md)). The chosen list the sync copy reads is the console's, in A23. Only when `MCP_SITE_INDEX_ENABLED` is on | Deleting the trip row lets sync restart after a trip. |
| A20 | The grant stop record | `IndexGrantStops`, append-only rows covering opt-in numbers, plus `IndexGrantUsage`, each person's operations per day | Deleting a stop row would let a restored grant row be used again. |
| A23 | Clears waiting for the index, opt-in screens and chosen sites | `IndexRequests` (each clear, waiting or accepted, and the per-person stops it wrote), `IndexOptInScreens` (the record number each screen read, its request id, the length picked, and the consent's PKCE verifier in an AES-GCM envelope under the data key bound to the screen) and `IndexChosenSites` ([search index console](index-console.md)). Only when `MCP_INDEX_GRANTS_ENABLED` is on | A waiting clear is what keeps a target out of search and its opt-ins unsent until the index records the clear. A screen's number is what the index judges an opt-in against. A chosen site row is what puts a site in search. |
| A22 | The sync copy's storage identity | A user-assigned identity, `<appName>-sync-storage`, attached only to the sync-only Container App. Storage Table Data Reader or Contributor on single tables (`infra/sync-tables.json`), and Key Vault Secrets User on the grant key and grant client secret alone ([sync-only copy](sync-copy.md#deploying-it)) | Read and write on the grant store, stop record, cursors, leases, usage, policy revision, site tripwire, audit and full-resync cap tables; read on the settings, deny lists, per-person overrides and mail settings, chosen sites, and the sync loop's switch; the grant key and the grant client secret. With the key, every opted-in person's grant (A18). Nothing on the session, MSAL cache or install nonce tables. |
| A24 | The sync loop's controls | Two tables. `IndexSyncControl` holds one row, the firm-wide switch, set by operators and only read by the sync copy. `IndexSyncResyncCap` holds one row per folder counting its walks from the start, written by the sync copy ([index sync loop](index-sync.md)) | Deleting or overwriting the switch row starts a stopped loop; deleting a cap row releases a held folder early. |
| A25 | The webhook's credentials and records | `IndexChangeSystems` (each system's limits, and an Entra object id or the salt its signing secret is derived from under `MCP_SESSION_HMAC_KEY`), `IndexChangeNonces`, `IndexChangeRequests`, `IndexRebuildCap` and `IndexCheckAsks` ([index changes webhook](index-changes.md)). Only when `MCP_INDEX_CHANGES_ENABLED` is on | With the session HMAC key, a salt yields that system's secret, which can stop or rebuild what its credential names. A cap row deleted releases a held partition early; an ask row added marks items for checking, which hides and reveals nothing. |

---

## Actors

| Actor | Starting position |
|---|---|
| External attacker | Internet access to the instance's public endpoints. No account in the tenant. |
| Malicious content author | Can put text in front of the model: an email to any user, a shared document, a meeting invite, a Teams message. Needs no access to the server at all. |
| Prompt-injected agent | A legitimate user's MCP client, steered by A9 content into calling tools the user did not intend. |
| Tenant insider | A signed-in member of the tenant using their own session for more than they should. |
| Token thief | Holds a copied session token (A3) from a laptop, backup, log, or config file. |
| Storage-only attacker | Read or write on the storage account without the app secrets: a leaked SAS, a backup copy, a storage-scoped role. |
| Azure operator | Contributor or Owner on the resource group. Controls the Container App and what it runs; reading a Key Vault value directly takes a data-plane role on the vault. |
| Upstream contributor | Can land code on this repository's `main`, which deploy forks track. |

---

## Trust boundaries

| ID | Boundary | Crossing it |
|---|---|---|
| TB1 | User device to server | MCP JSON-RPC and install polling over TLS, authenticated by the session token. |
| TB2 | Browser to server | OAuth redirects and the admin SPA, authenticated by the `mcp_session` cookie; the admin API also requires the `mcp_console` cookie (section 7). |
| TB3 | Server to Entra ID | Confidential-client authorization code and refresh-token redemption. |
| TB4 | Server to Microsoft Graph | Delegated access tokens. Graph enforces the user's own permissions. |
| TB5 | Server to Table Storage | Entra token for the app's runtime identity; the account refuses shared-key auth. Everything at rest is here. |
| TB6 | Azure control plane to runtime | Resource-group roles, Key Vault and storage data roles, the Container App's Key Vault references, the deploy principal. |
| TB7 | Server to user device, as a code source | Installers, the shim and the desktop extension's auto-update are fetched from the instance and executed locally. |
| TB8 | Tenant content to model | Untrusted text from mail, files and events enters model context and can steer tool calls. This is a boundary in data, not in network. |
| TB9 | A firm's own system to server | The index changes webhook (section 22), authenticated per request by an Entra app-only token or an HMAC signature under a secret that expires. Takes no session, agent key or console cookie, and reaches nothing else. |

---

## Assumptions

- Entra ID and Microsoft Graph enforce delegated permissions correctly. A token
  for user U cannot reach what U cannot reach.
- TLS terminates at the Container Apps ingress and the ingress refuses plain HTTP
  (`allowInsecure: false` in [`infra/main.bicep`](../infra/main.bicep)).
- The operator keeps the resource group's privileged roles to people trusted
  with every user's Graph access. Section 6 explains why that is literal.
- The MCP client shows tool calls to the user and lets them refuse. The server
  cannot verify this and does not rely on it for any control in this document.
- The model provider's handling of tool results is governed by the operator's
  agreement with that provider, not by this server.

---

## 1. Delegated OAuth and consent

Sign-in is MSAL's authorization-code flow against a tenant-specific authority
([`graphClient.ts`](../src/services/graphClient.ts) `getMsalApp`,
[`login.ts`](../src/functions/auth/login.ts),
[`callback.ts`](../src/functions/auth/callback.ts)). Consent is granted once by an
administrator for the whole permission set ([`entra-setup.md`](entra-setup.md)).

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 1.1 | S | Login CSRF: an attacker completes the callback in a victim's browser with the attacker's code, so the victim works inside the attacker's account. | Random `state` in an HttpOnly, Secure, `SameSite=Lax` cookie, compared with the query value; mismatch is a 403. | None found. |
| 1.2 | S, E | Authorization-code interception or injection. | Confidential client: redeeming a code needs the client secret. Redirect URI must match the registration. PKCE with S256 on every sign-in: `login` keeps the verifier in an HttpOnly, Secure, `SameSite=Lax` cookie beside `state`, and the callback refuses to redeem without it, so a code issued to another browser's flow does not redeem here. `login` also sends a random `nonce`, kept the same way, and MSAL rejects an ID token whose `nonce` claim is missing or different. | None found. |
| 1.3 | E | Over-broad consent: the registration grants more than the enabled tools need, so a stolen token reaches more. | All permissions delegated; no application permissions. Setup guide tells operators to drop permissions for services they do not enable. | Sites and Files are granted ReadWrite tenant-wide because Graph has no narrower delegated scope that fits; tracked separately. `Directory.Read.All` is carried only for the admin check; a narrower role-read scope is tracked separately. |
| 1.4 | S | Device-code phishing through the anonymous `GET /api/auth/device` route. | Single-tenant authority; foreign-tenant accounts rejected. The route never returns the session token it creates, so a phisher gains no session. | The route is dead weight: an anonymous endpoint that starts a 15-minute background flow per call and offers a sign-in path Conditional Access may treat differently. Removal is tracked separately. |
| 1.5 | I | Consent prompt hides scope from users. | Admin consent once, so users see no prompt and cannot be tricked into granting more. | Accepted: users are not asked, by design. The operator is the consent authority. |
| 1.6 | D | Client secret expiry takes every user out at once. | Documented rotation in the [runbook](operations-runbook.md). | Expiry alerting is tracked separately. |
| 1.7 | I | Error text leaks configuration. | `login` and the callback return generic errors; the exception text goes to the log only. | None found. |

---

## 2. Token cache and credential envelopes

[`credentialCrypto.ts`](../src/services/credentialCrypto.ts) holds the
primitives: HMAC-SHA256 over session tokens, and AES-256-GCM envelopes for access
tokens and the MSAL cache. Each envelope is bound by GCM additional authenticated
data to its table, partition, row and column, so an envelope copied into another
row fails to decrypt. A session row's access-token envelope also binds the row's
`userId`, `homeAccountId` and `tenantId`, so editing any of them fails the row's
authentication. Envelopes written before those bindings are still readable until
the operator sets `MCP_ENVELOPE_REQUIRE_AAD=true` and
`MCP_SESSION_REQUIRE_IDENTITY_BINDING=true`
([runbook](operations-runbook.md#credential-envelope-row-binding-mcp_envelope_require_aad)).

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 2.1 | I | Storage-only attacker reads refresh and access tokens. | Both are AES-256-GCM ciphertext under a key that is not in storage. Session tokens are stored only as a keyed HMAC. | Holds against a storage-only attacker: the DEK is in Key Vault, and no storage credential sits beside it. Who can still reach the DEK is row 6.2. |
| 2.2 | T, E | Storage writer moves user A's access-token envelope into user B's row, so B's session acts as A. | AAD binds each envelope to its row; a moved envelope fails authentication. 16-byte tag enforced. | Until `MCP_ENVELOPE_REQUIRE_AAD=true` is set, an unbound legacy envelope still moves. Operator action, documented; the admin console's Readiness panel reports the flag as open until it is set. |
| 2.3 | T, E | Storage writer edits the plaintext columns next to the envelope instead of the envelope, for example repointing a session's `homeAccountId` at another user's MSAL account so the next silent refresh returns that user's token. | `userId`, `homeAccountId` and `tenantId` are in the access-token envelope's AAD. Editing any of them makes the envelope fail to decrypt, so the session fails authentication before a refresh or a policy lookup reads them. Older row-only envelopes are rewritten identity-bound on first read. | Until `MCP_SESSION_REQUIRE_IDENTITY_BINDING=true` is set, a row still carrying a row-only or unbound envelope (or one the writer kept from before the rewrite) can still be edited. Operator action, documented; the admin console's Readiness panel reports the flag as open until it is set. `displayName` and `email` stay unbound: display only, not used for authorization. |
| 2.4 | I, D | Refresh tokens pooled in one place, or lost to a concurrent write. | Each account's MSAL cache is its own row, AAD-bound to that row, and each account has its own MSAL client in memory ([`graphClient.ts`](../src/services/graphClient.ts) `acquireTokenSilent`), so loading one user's cache never loads another's. Every write is conditional on the ETag read before it, or create-only for a new row. A write that loses to another replica leaves that replica's cache in place, which holds a refresh token for the same account issued moments apart. A row holds one account, so its size does not grow with the number of users. The single shared row earlier releases wrote is split into per-account rows and deleted on first access (`splitLegacyMsalCache`). | A replica keeps the caches of accounts it served recently in memory (up to 1,000, least recently used evicted); reading process memory is section 11.3. |
| 2.5 | T | Truncated GCM tag accepted. | Tag length pinned to 16 bytes on decrypt. | None. |
| 2.6 | I | Key reuse across deployments. | Generated per deployment; README says never reuse across tenants. | Not enforced. Startup validation of key shape is tracked separately. |
| 2.7 | R, I | Key rotation. | Rotating either key signs everyone out; documented as the fastest kill switch. | No dual-key period, so rotation is always disruptive. Accepted. |

---

## 3. MCP session state

The server keeps no MCP-protocol session state. Each JSON-RPC request carries
the session token, and [`authMiddleware.ts`](../src/services/authMiddleware.ts)
`authenticateRequest` resolves it. A session has a 30-day absolute cap and a
7-day renewal window ([`tokenCache.ts`](../src/services/tokenCache.ts)). The
renewal window is not an idle timeout: a session unused for longer is renewed
through MSAL silent refresh on its next request, and ends only if that refresh
fails. Each
replica keeps an in-memory cache of sessions it has seen, keyed by token hash.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 3.1 | S | Guessing a session token. | 32 random bytes; lookup by HMAC; no client-supplied user ID is trusted. | None. |
| 3.2 | S | Stolen token used indefinitely. | 30-day absolute cap for a session token (an agent key's session is capped by the key's own chosen lifetime instead, row 3.8), anchored on an immutable creation time and checked before any refresh. A session with neither timestamp has no anchor and is rejected. Entra revocation ends a session at its next token refresh. The 7-day window is documented as renewal, not an idle timeout, so nothing claims a shorter bound than the cap. | A stolen token stays usable for up to 30 days unless the refresh token is revoked in Entra; an idle timeout would not shorten that, because a stolen token in use is never idle. Accepted. |
| 3.3 | E | Revoked session keeps working. Logout, the credential purge script, or deleting rows by hand. | Logout deletes all of the user's rows and evicts every cached session for the user on the replica that handled it. Other replicas re-check a cached session's row at most every 30 seconds on use and drop it once the row is gone, so a deleted session stops authenticating everywhere within 30 seconds ([`tokenCache.ts`](../src/services/tokenCache.ts) `SESSION_REVALIDATE_MS`). Writes back to an existing session are conditional updates, so a refresh inside that window fails instead of recreating the row, and evicts the session at once. Entra "revoke sessions" kills the refresh token. Key rotation (new revision, new process) clears everything. | While storage is unreachable a replica keeps serving a cached session for up to 5 minutes past its last check, then refuses it with a 503 (`SESSION_REVALIDATE_MAX_STALE_MS`); accepted, so a storage blip does not sign everyone out. An admin action to revoke a named user's sessions is tracked separately. |
| 3.4 | T | Cross-site request forgery against cookie-authenticated routes. | `mcp_session` is HttpOnly, Secure, `SameSite=Lax`, so it is not sent on cross-site POSTs. No CORS headers are emitted. On top of that, the cookie authenticates nothing without the Origin check ([`consoleSession.ts`](../src/services/consoleSession.ts) `checkBrowserOrigin`): `Origin`, when sent, must be the instance's own; `Sec-Fetch-Site` must be `same-origin` (or `none` for a typed GET); a write must carry `Origin`. That refuses a same-site sibling subdomain, which SameSite alone does not. `authenticateRequest` and `authenticateRequestAllowExpired` take the cookie only past the check, so it covers `/api/mail/settings`, the REST tool routes, `/api/mcp` and `/api/auth/refresh` in one place; the admin API, logout and the install-confirm form run it too. A failed check drops the cookie, so the request is unauthenticated. Bearer and `x-session-token` are not checked: a page on another origin cannot set them without a preflight, which nothing answers. The admin API's `mcp_console` cookie is `SameSite=Strict`. Logout is a POST. | A browser that sends neither `Origin` nor `Sec-Fetch-Site` on a GET (none current) is refused. Accepted. |
| 3.5 | I | Session token leaks from the client. | The desktop extension and the script installers both keep it in the OS keychain, DPAPI, or libsecret, falling back to a 0600 file. The installers hand it to the shim on stdin (`--store-token`) and the MCP client config names only the store (`--token-store`), so no config file holds the token. The `.backup` copies the installers write are 0600 and have the earlier installer's bearer header removed. A release gate runs each installer's config writer with a token in scope and fails if one reaches the config or the backup ([installer-release-gates.md](installer-release-gates.md)). | A config written by an earlier installer keeps its token until the installer is re-run, and that token stays valid until the 30-day cap. The macOS `security` CLI takes the token on argv for the moment it runs, the same as the extension. Accepted. |
| 3.6 | R | Several devices share one identity. | Each device gets its own session row and an optional device label that the audit log records. | None. |
| 3.7 | E | `tools/list` shows tools the user cannot use. | Filtered by enabled services, overrides and read-only. Call-time checks are the backstop. | If policy cannot be read, `tools/list` shows everything. Display only; every call is still checked and those checks fail closed. Accepted. |
| 3.8 | S, E | An agent API key is used to reach more than its owner meant, or by someone other than the app it was minted for. | A key is 32 random bytes behind a fixed prefix, looked up by HMAC with a constant-time compare, and resolves only to a `client` session of its owner that inherits the owner's absolute-lifetime anchor; it is never an identity of its own and holds no Graph permission the owner lacks. Its policy (services, read-only set, SharePoint sites) can only narrow, the tenant's key policy narrows every key further on each request, and `tools/list` and `tools/call`, the REST policy wrapper, the site allow-list and the search post-filters all read the same effective policy ([`agentKeys.ts`](../src/services/agentKeys.ts), `agentKeyEnforcement.test.ts`). Revocation deletes the bound session, so it propagates like logout; signing the owner out ends every key; an admin can switch keys off tenant-wide. Every call under a key carries `agent-key:<label>#<id>` in the audit `deviceLabel`. A key can carry its own folder, mail-folder and calendar deny entries on top of its owner's, read at every deny check of a request the key authenticated through the request scope, and a key presented outside a request scope is refused rather than checked without them ([agent-api-keys.md](agent-api-keys.md), `agentKeyDenyList.test.ts`). A key's session is capped by the key's own lifetime rather than the 30-day sign-in cap: the owner chooses it, the tenant bounds it (`maxKeyLifetimeDays`, 365 by default, settable to 30), a calendar reminder precedes expiry, and the owner's refresh token remains the floor underneath. | A copied key can be used for the rest of its chosen lifetime, which may exceed 30 days, until revoked; accepted, since the credential exists to run unattended and both owner and admin can end it at once. Conditional Access is evaluated when the owner signs in, not when the key is used, so a copied key works from a non-compliant device until revoked or expired (gap register). |

---

## 4. Client install and update

Users connect through `install.sh`, `install.ps1` or the desktop extension, all
served by the instance ([`installEndpoint.ts`](../src/functions/install/installEndpoint.ts)).
The installer generates a verifier, opens a sign-in URL carrying its SHA-256, and
polls [`install-poll`](../src/functions/auth/installPoll.ts) with the verifier
until a session has been attached to it. It also prints a confirmation code
derived from the challenge ([`installConfirm.ts`](../src/services/installConfirm.ts)).
After sign-in the callback does not attach anything: it records a pending
handoff and sends the browser to
[`install-confirm`](../src/functions/auth/installConfirm.ts), which, only once
the user has entered that code, mints the installer a client session of its own
and attaches that. The installer never receives the browser's token. The extension also checks the
instance for a newer version of itself at startup and overwrites its own files.

The desktop extension connects to its MCP client before it signs in, so a
client's connect timeout cannot kill a sign-in midway. The first tool call that
needs a session starts the sign-in and answers with an error naming the
confirmation code. While that sign-in is in flight the extension keeps its
verifier in a 0600 file in the user's home directory, for at most the login
route's 10-minute cookie lifetime, so a relaunch adopts it instead of opening
another. Reading that file yields a session only to someone who can already read
the user's home directory, and only if the user then finishes that sign-in and
enters its code: the same reach as the token's 0600 file fallback.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 4.1 | S, E | Someone other than the installer that started the sign-in collects the resulting session. Whoever writes a sign-in link holds its verifier, so a link sent to a user who then signs in would otherwise deliver that user's session to the link's author; with admin consent already granted the user sees an ordinary sign-in. | Verifier/challenge split: the URL carries only the hash, so a party that only sees the URL cannot poll. The callback never attaches a session to the challenge on its own. The browser lands on `install-confirm`, which names the signed-in account and the installer's device label, and attaches the session only after the user types the code the installer printed. Someone who was only sent a link has no installer and so no code; "This wasn't me" discards the request. The handoff is bound to the browser that signed in (HttpOnly cookie, and the request must carry the session the callback issued to that browser, from which the installer's separate client session is minted). The form POST must pass the Origin check in 3.4, so a sibling-subdomain page cannot submit a code its author knows. Five wrong codes discard it. One-time consumption with ETag race guards at both steps. 5-minute window. | Residual: a user persuaded to type a code that someone else supplies, the same social-engineering shape as device-code phishing. The page warns against it, but the device label is whatever the installer sent and is not verified. Accepted. |
| 4.2 | I | Session token at rest during handoff. | The `mcpInstallNonces` row holds the token as an AES-GCM envelope bound to its row (the DEK and AAD scheme of section 2, [`tableStorage.ts`](../src/services/tableStorage.ts) `attachSessionToInstallNonce`). A row without a valid envelope, including one written before encryption, is deleted and never returned. The poll response is consumed once, pending handoffs awaiting confirmation hold only the keyed hash of the token, and nonce and handoff rows past their 5-minute expiry are deleted by the server whether or not anyone polls (`purgeExpiredInstallNonces`). `install.sh` writes the poll response to a `mktemp` file (0600, unpredictable name) removed on exit, and passes the token to curl and the shim on stdin, not argv. `install.ps1` keeps it in memory. | The purge is not a timer trigger: it starts from session writes, token lookups and install traffic, at most every 10 minutes per replica, so an abandoned row can outlive its expiry on an idle instance. It is encrypted meanwhile. Accepted. |
| 4.3 | T, E | Instance pushes code to every client. | The extension only updates to a strictly newer version. Every update is signed with an Ed25519 key derived from the instance's HMAC key, and the served code carries the public half; from 2.11.0 the extension applies only a payload that verifies against it, and checks the version inside the signed payload so an old one cannot be replayed ([`extensionSigning.ts`](../src/services/extensionSigning.ts), [`extension-update.js`](../src/install/extension-update.js)). Every payload path must resolve inside the extension directory, after symlink resolution, and the whole set is checked before anything is written. The origin baked into served code and installers comes from `OAUTH_REDIRECT_URI`; forwarded host headers are not read. CI holds the origin, the signing and the verify-before-apply as release gates on every pull request, against the source and the built image ([installer-release-gates.md](installer-release-gates.md)). | The signing key sits on the instance, so this stops anyone who can shape a response without the instance's secrets (a proxy, a cache, a forged host header), not someone who holds them. Clients before 2.11.0 do not verify, and take the 2.11.0 update unsigned. Rotating the HMAC key rotates the signing key, and installed extensions then refuse updates until reinstalled. Accepted. |
| 4.4 | I | Shim reads local files and sends them to the server. | Only for attachment and upload arguments; limited to `~/Downloads`, `~/Documents` and OneDrive sync folders; refuses dotfiles and dot-directories after resolving symlinks; 10 MB cap. | A steered agent can still attach any file under those folders. See 9.4. |
| 4.5 | T | `curl \| bash` from a spoofed host. | TLS to the instance's own hostname. | Inherent to the pattern. Operators who need more can distribute the shim through their own software channel. Accepted. |

---

## 5. Tenant isolation

Each instance serves one Entra tenant, in that tenant's own Azure subscription,
with its own app registration, keys and storage. There is no shared
infrastructure between deployments.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 5.1 | S, E | User from another tenant signs in. | MSAL authority is `login.microsoftonline.com/<AZURE_TENANT_ID>`; the server refuses to build an MSAL client without it. The callback and device flow also compare the account's tenant with `AZURE_TENANT_ID` and refuse a mismatch. | None. The README's multi-tenant section describes a mode the code does not support; foreign-tenant users are refused. |
| 5.2 | E | Guest (B2B) accounts. | The tenant compared is the one in the account's home ID, so a guest whose home tenant differs is refused. | Behaviour to confirm in the penetration test; it is a side effect of 5.1, not a designed control. |
| 5.3 | I | One deployment's credentials work against another. | Keys, client secrets and storage are per deployment. Session tokens are only meaningful against the storage and HMAC key that issued them. | Key reuse across deployments is possible if an operator copies values. Documented, not enforced. |
| 5.4 | E | Upstream change reaches every deployment at once. | `main` is protected, reviewed and CI-gated. | Section 11. |
| 5.5 | I | One user reads another user's data inside the tenant. | Every Graph call uses the caller's own delegated token, so Graph applies that user's permissions. Session lookup is by token, never by a client-supplied user ID. | Server-side policy keyed on `userId` relies on the session row's identity binding (2.3). |

---

## 6. Table Storage

The server reaches Storage with an Entra token for its user-assigned runtime
identity, which holds Storage Table Data Contributor on the account and Key Vault
Secrets User on the vault ([`storageClient.ts`](../src/services/storageClient.ts),
[`infra/key-vault.bicep`](../infra/key-vault.bicep)). The account created by
[`infra/main.bicep`](../infra/main.bicep) has shared-key access off, so neither
an account key nor a SAS signed with one is accepted. The client secret and both
application keys are Key Vault secrets; the Container App holds versioned
references to them. Tables are created by the Bicep templates or on first use: `mcpSessions`, `mcpMsalCache`, `mcpInstallNonces`, the
policy tables, and `auditLog` ([`infra/main.bicep`](../infra/main.bicep),
[`tableStorage.ts`](../src/services/tableStorage.ts)).

The policy tables are copied, whole, to a second account after every change and
about hourly ([`settingsBackup.ts`](../src/services/settingsBackup.ts),
[`infra/settings-backup.bicep`](../infra/settings-backup.bicep)). That account
is Entra-only, versioned and under a locked time-based retention policy with a
delete lock, and the runtime identity holds Storage Blob Data Contributor on
its one container and nothing else ([settings backup](settings-backup.md)).

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 6.1 | I | Storage copy (backup, leaked SAS) yields credentials. | Envelopes and HMAC, section 2, including the install-handoff token in `mcpInstallNonces` (4.2). Shared-key access off, so a leaked account key or key-signed SAS is refused. HTTPS only, TLS 1.2 minimum, no public blob access. | None. |
| 6.2 | E | Azure operator reads everything. | The DEK, HMAC key and client secret are in an RBAC-mode Key Vault with purge protection; the Container App holds references, so reading its secrets yields URIs, not values. Reading a value directly takes a data-plane role on the vault, which Contributor does not include and only Owner or User Access Administrator can grant, and every read is logged to the instance's Log Analytics workspace. Storage takes an Entra token, so there is no storage key in the app or in deployment history. | Residual, not closed: Contributor on the resource group still controls the runtime. It can exec into a replica or roll a revision running its own image and read the resolved keys from the environment, and it can change the vault's and the storage account's settings, including turning shared-key access back on. Those are deliberate, logged control-plane writes rather than a passive read, so the Activity Log is the record; who holds Contributor remains the control that matters. Both the account and the vault are reachable from public networks, because the Consumption profile has no VNet integration; private endpoints are tracked separately. |
| 6.3 | T | Storage writer widens policy (removes deny entries, empties the allow-list, lifts draft enforcement). | Deleting or emptying a settings table, or deleting a tenant-wide settings row, is detected against a marker kept in its own table, and every Microsoft 365 call is refused until an administrator confirms ([`settingsIntegrity.ts`](../src/services/settingsIntegrity.ts)). The same covers loss that is not an attack: a table deleted by mistake or a restore from the wrong copy. A write-once snapshot holds every earlier state for the retention period, and the hourly snapshot records a direct storage write within the hour, so a changed value is visible by comparing snapshots and is undone by a restore (7.8). | A writer who changes a value, or deletes single entries and leaves the table's sentinel row, is not detected at once, only at the next snapshot comparison; nor is one who deletes the marker table along with the settings, which reads as a new install. Covered by 6.2 (who can write). A change made through the admin API is audited with its before and after values (7.5); a direct storage write is not. |
| 6.4 | T, R | Storage writer edits or deletes audit rows. | None. The audit table is writable by the app's runtime identity and by anyone holding a data role on the account. | Audit export to an append-only store is tracked separately. |
| 6.5 | D | Storage unavailable. | A session lookup storage cannot answer throws `SessionStoreUnavailableError` ([`sessionStoreError.ts`](../src/services/sessionStoreError.ts)) instead of reporting an unknown token, and the request gets a 503 with `Retry-After`, never an authenticated result and never a 401 that sends the client to sign in again. Remaining token candidates on the request are not tried after one goes unanswered. Logout answers 503 with the cookies left in place, since it could not end the session. Deny-list checks fail closed. Service, read-only, override and draft-policy reads propagate the error, so the call fails. | Audit writes fail open (6.4, section 8). |
| 6.6 | I | Settings snapshots read by someone who should not see them. | A separate account with shared-key access off; the only data role the deployment grants is the runtime identity's, on the snapshot container. A snapshot carries no tokens, keys, sessions, MSAL cache or message content: those tables are excluded by a fixed list ([`settingsSnapshot.ts`](../src/services/settingsSnapshot.ts)), and a test checks no snapshot names them. | A snapshot holds user object ids, the names on deny entries, folder, mailbox and SharePoint paths and sensitivity label ids, which are personal data and say where the sensitive material is. Anyone granted a data reader role on the account, or able to grant one (Owner, User Access Administrator), can read every snapshot for the retention period. The same people can already read the settings tables (6.2). |
| 6.7 | T, R | Snapshots rewritten or deleted to hide a policy change or defeat a restore. | Version-level time-based retention: nothing written can be changed or deleted before it is `settingsBackupRetentionDays` old (90 by default), by any principal. Writing over a snapshot's name is accepted by Azure and adds a version; the original stays, and a restore reads the version written first ([`settingsSnapshotStore.ts`](../src/services/settingsSnapshotStore.ts)). The app itself writes with `If-None-Match: *` and never overwrites. A `CanNotDelete` lock on the account. A restore checks each snapshot's schema version and `sha256` checksum and refuses on any mismatch. | The retention policy is created Unlocked and locked as go-live item 8.11. Until then, an Owner can shorten or remove it. After the lock, retention can only grow. Whoever holds the runtime identity can also add a forged snapshot under a new name with an earlier time in it: the checksum is not a signature. The preview lists every change a restore would make and marks the ones that loosen access, and the blob's creation time, which the writer cannot set, shows when it was really written. |
| 6.8 | D | Snapshots stop being written, unnoticed. | A failed change snapshot logs `ALERT settings change has no snapshot` and writes a `settings.backup` audit row with result `denied`; the templates create a Log Analytics alert rule on that row. A check every ten minutes writes a `catch-up` snapshot once storage answers. The admin console shows the last snapshot's age and flags a change with no snapshot, or none for two hours. A failed snapshot never blocks or rolls back the change it follows. | The alert reaches a person only once an action group is attached (`settingsBackupAlertActionGroupId`). An install deployed before this feature has backup off until the runbook's steps are run; the console says so. |

---

## 7. Admin surface

The admin SPA is served from the site root and calls `/api/manage/*`. Every
admin route authenticates a console session (below), then calls Graph `/me/transitiveMemberOf`
with the caller's own token and requires the Global Administrator role
(`checkGlobalAdmin`). The check runs on every request and fails closed. The
Functions host's own `/admin/*` API is master-key protected and never reaches
this code ([runbook](operations-runbook.md#reserved-paths)).

The admin API does not take the session token an MCP client holds.
`authenticateConsoleRequest` ([`authMiddleware.ts`](../src/services/authMiddleware.ts))
ignores the bearer and `x-session-token` headers, reads the session from the
`mcp_session` cookie, and also requires an `mcp_console` cookie
([`consoleSession.ts`](../src/services/consoleSession.ts)). That cookie is
minted only by the OAuth callback, is HttpOnly and `SameSite=Strict`, is bound
by HMAC to the exact `mcp_session` value beside it, and lasts 30 minutes idle
and 8 hours at most. The session behind the cookie must be a browser session,
which an MCP client never holds (7.3). The request must also pass the Origin
check in 3.4.
Operator view: [Admin API sessions](operations-runbook.md#admin-api-sessions).

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 7.1 | E | Non-admin calls an admin route. | Per-request Global Administrator check against Graph, fail closed. | Only active role assignments count; that is the intended behaviour. Allowing a lesser role or a group is tracked separately. |
| 7.2 | E | Non-admin edits another user's deny list (IDOR). | User deny-list routes allow a different `targetUserId` only for a Global Administrator. | None. |
| 7.3 | E | The MCP client's token is an admin credential. | `/api/manage/*` authenticates only a console session: the `mcp_session` cookie plus an `mcp_console` cookie bound to it by HMAC, minted only at interactive sign-in, never handed to a client, 30 minutes idle and 8 hours absolute. The session behind the cookie must be a browser session. The install flow never hands a client the browser's token: install-confirm mints the installer a separate client session (its own token and row, same user, same absolute-lifetime anchor), and device-code sign-in also produces a client session. So the token in a Global Administrator's MCP config, keychain or desktop extension is refused as a bearer, as `x-session-token`, and as a forged `mcp_session` cookie, and also beside a stolen `mcp_console` cookie: the console cookie's MAC covers the browser's token, and the client's session is not a browser session. Sessions written before session kinds existed are refused too, since such a row may share its token with an installed client. A test walks every `api/manage/` route registration and fails if one authenticates any other way. | None. |
| 7.4 | T | XSS in the admin SPA. | React rendering; CSP with `default-src 'none'`, `script-src 'self'` (no inline script), `frame-ancestors 'none'`, `form-action` and `connect-src` restricted. Runtime config travels as a non-executable `type="application/json"` data block, JSON-escaped for script context and read with `JSON.parse`. The session cookies are HttpOnly, so script that did run could act as the user in the page but not read the credentials. | `style-src` still allows `'unsafe-inline'`, which permits CSS injection but not script. Accepted. |
| 7.5 | R | Admin changes are not attributable. | Every policy change through the API writes an audit row naming the admin, the target, and the value before and after: global and per-user deny lists (add, remove, clear), enabled services, read-only services, allowed sites, per-user service overrides, mail config, draft-mode policy, and outbound policy. A caller refused by the Global Administrator check is audited under the operation it attempted. | Before and after are capped at 8,000 characters each; a longer value is cut and marked. |
| 7.6 | I | Admin reads tenant directory. | `tenant-users` requires Global Administrator and uses the admin's own token. | None. |
| 7.7 | E | An agent API key is used as an admin credential, to mint further keys, or to loosen a control its owner set. | The key routes and the key-policy route live under `/api/manage/*` and take only a console session, so a key can neither read nor change key state; `POST /api/mail/settings` refuses a key and audits it, so a key cannot switch its owner to send mode; `POST /api/auth/logout` refuses a key; `/api/auth/refresh` does not know keys. A non-admin can list, edit and revoke only their own keys; `?all=true` and another user's keys need Global Administrator, refusals audited under `admin.agent_keys.read`, `policy.agent_key.update` and `policy.agent_key.revoke`. An administrator can only narrow another user's key, never widen it, since the key acts on the owner's data; an owner may widen their own unless the tenant's `ownersMayWiden` is off, and every edit is audited with the policy before and after. | A widened key reaches wherever the owner deployed it. Accepted: the owner is the one widening, the interface says so at the point of change, and the tenant can make keys narrow-only. |
| 7.8 | E, T | A settings restore used to widen policy, or to bring back a revoked key or a signed-out session. | Restore routes are under `/api/manage/*`, so they take only a Global Administrator's console session; agent keys and installed clients cannot reach them (7.3). The preview marks every change that loosens access, and the restore is refused unless those were acknowledged and unless the settings are still those the preview was computed against. Each restore first writes a `pre-restore` snapshot, refusing to start if it cannot, and is audited at start, end and on refusal as `policy.settings.restore`. Sessions, the MSAL cache, install nonces and agent keys are in no snapshot, so a restore cannot touch them: a key revoked after the snapshot stays revoked, and a test holds that. Changes that tighten are applied before those that loosen, so a restore cut short before it sends its first loosening write is no looser than where it began; one cut short after it reports how many of the acknowledged loosening changes landed, and a write that failed without a definite answer from storage is reported as one that may have landed, in the console, the command and the audit row. Every settings write renews the lease immediately before each mutation and is refused with 409 if the lease was taken over. Snapshots are taken under the cross-replica settings lease, renewed and checked before each snapshot is stored and before each restore write, and each capture reads the tables twice and keeps the result only when every row and ETag agree, so a snapshot is the settings at one instant even if a write lands without the lease. The restore command needs the same storage roles the app holds, refuses another tenant's snapshot without `--force-tenant`, and audits under the name given in `--by`. | A Global Administrator can restore an older, looser policy on purpose. That is the feature; the audit row and the loosening acknowledgement are the record. A restore interrupted part way through its acknowledged loosening changes leaves some applied; it says so, and the pre-restore snapshot undoes it. A settings write whose single storage request outlives the whole lease after its renewal, with every heartbeat failing, still lands under the next holder, because Table Storage cannot condition it on the lease row; that change can lack a restore point of its own, the holder alerts, and the change marker forces a catch-up snapshot (docs/settings-backup.md, "What the lease does not cover"). |

---

## 8. Audit log

[`auditLog.ts`](../src/services/auditLog.ts) `logAccess` writes one row per
allowed or denied tool call on both surfaces, partitioned by tenant, newest
first, plus one per authentication event and per admin policy change. A Global
Administrator reads or exports it from `/api/manage/audit-log`.

Each row carries the client address from
[`clientAddress.ts`](../src/services/clientAddress.ts): the entry the ingress
appended to `X-Forwarded-For` (the rightmost, or the one
`RATE_LIMIT_TRUSTED_PROXY_HOPS` names), with any port dropped and an IPv6
address kept whole. `withSecurity` runs every route's handler in a per-request
scope holding that address, so rows written deep inside an MCP tool call get it
without the call site passing it down.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 8.1 | R | A tool call happens without a record. | Every MCP `tools/call` path and every REST route through `withPolicyEnforcement` logs. A read through an index grant is the exception the other way: its row is written first and the read is refused when it can't be (row 18.6). | Writes are fire-and-forget: a failed write is logged to the console and the call proceeds. Retention is row 8.6; a SIEM path is tracked separately. |
| 8.2 | R | A security-relevant event that is not a tool call goes unrecorded. | Audited as `auth.*`: sign-in and each way it fails (identity-platform error, state mismatch, missing PKCE verifier or nonce, missing code, foreign tenant, callback error) and device-code sign-in, both under the instance's own tenant with no actor when no user was identified; logout that ended a session; refresh and in-request session renewal, success and failure; both ends of the install handoff (`attach` when install-confirm binds the session after the right code, `confirm` when the user declines it or five wrong codes discard it, `poll` when the installer collects it, and an expired nonce). Admin policy changes and refused admin checks: 7.5. | Anonymous requests that never reach a session are not recorded (a logout with no session, an unknown install verifier, an unauthenticated tool call, an index changes webhook call that proves no credential), because anyone could fill the table with them; the rate limiter and the console log cover those. A device-code sign-in records the address that started the flow, not the device the user signed in on, which the server never sees. |
| 8.3 | S, R | Recorded client address is wrong. | Every row, REST and MCP, records the ingress-appended forwarded address, never an entry the client wrote, and records nothing when that entry is not an IP address. | Correct only while `RATE_LIMIT_TRUSTED_PROXY_HOPS` matches the proxies actually in front of the app. Set too high, the address is again one the client chose; set too low, every row shows the proxy. |
| 8.4 | T | Audit rows edited or deleted. | Only a Global Administrator can read them through the API; nothing in the API deletes them. | Anyone with the storage key can. No hash chain or immutable copy. Section 6.4. |
| 8.5 | I | Audit rows hold tenant content. | Rows carry identifiers and paths, not message or file bodies. | Paths and denial reasons can include folder and file names. Accepted, and stated here so a reviewer does not read "stores no tenant content" as "stores no names". |
| 8.6 | D | Unbounded growth. | `auditLog` rows older than `AUDIT_LOG_RETENTION_DAYS` (default 365) are deleted by a purge that runs at most once a day per replica, started from the first audited call after the last run, and logs one line per run so a stopped purge shows in Log Analytics ([`auditLog.ts`](../src/services/auditLog.ts) `maybePurgeAuditLog`, [runbook](operations-runbook.md#audit-log-retention)). The `M365McpAudit_CL` copy and the console logs are bounded by Log Analytics retention instead: 90 days on the workspace in the Bicep, which the table follows unless its own total retention is set ([runbook](operations-runbook.md#log-analytics-retention)). Queries capped at 1,000 rows and a 10,000-row scan for substring filters. | The purge is not a timer trigger, so on an idle instance expired rows stay until the next call; no new rows are written meanwhile. One run deletes at most 50,000 rows, so a backlog (a first deploy over an old table, or a shortened window) clears over several days. `AUDIT_LOG_RETENTION_DAYS=0` turns the purge off and growth is unbounded again. The purge keeps no copy: a record needed past the window has to be exported before it goes. Accepted. |

---

## 9. Prompt and tool abuse, confused-deputy paths

The model reads untrusted content (TB8) and then chooses tool calls that run
with the user's delegated authority. The server cannot tell an instruction the
user gave from one an email gave. Its controls therefore limit what any call can
do, rather than trying to judge intent.

Controls available to an operator: per-service enablement (mail and SharePoint
only by default), per-user service overrides, per-service read-only mode (write
tools hidden and refused), the SharePoint site allow-list, two-tier deny lists,
default deny folders, blocked sensitivity labels, enforced draft mode, the outbound policy for calendar
invitations, response comments and Teams sends, strict argument validation (unknown
parameters refused, opaque IDs checked before they reach a Graph path), and the
shim's local-file limits.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 9.1 | E | Injected prompt sends mail to an outside address. | Draft mode by default. `set_email_output_mode` only tightens to draft: `send` is refused for every user, enforced or not, and audited as denied, so the agent cannot switch itself to send and then `send_mail`. Only the user (web UI, `POST /api/mail/settings`) loosens it. An admin can also enforce draft mode so `send_mail` drafts, `send_draft` refuses, and the user cannot switch either. | A user who chooses send mode in the web UI has accepted direct delivery, and from then on an injected `send_mail` delivers. Enforcement is the answer where that choice should not be the user's. The REST route accepts `send` from any holder of the user's session token, by design, since the web UI uses it; no MCP tool returns that token, so an agent reaches the route only if it can read the token some other way, such as off the user's disk. |
| 9.2 | I, E | Injected prompt exfiltrates through a channel draft mode does not cover. | Calendar and Teams are off unless enabled; read-only mode can cover calendar. The outbound policy (`services/outboundPolicy.ts`) lets a Global Admin set calendar invitations (`create_event`, organizer edits through `update_event`, `move_event` including `force`), comments on `respond_to_event`, and Teams chat and channel sends to allow, internal only, or block, tenant-wide or per user. Internal only checks every recipient against the tenant's verified domains and, for Teams members, the home tenant; a channel is checked through `/allMembers`, so a shared channel's indirect members from other teams are counted. Refusals are logged as denied on both the MCP and REST surfaces, and the check fails closed when the policy, the domain list or the member list cannot be read. | The default is allow, so an operator has to set it. There is no hold: Graph has no draft state for an invitation or a chat message, so the human step is a refusal and a manual send. Internal only trusts every verified domain equally and matches domains exactly, so a partner domain cannot be allowed without allowing all external recipients. Internal only for Teams needs `ChatMember.Read` and `ChannelMember.Read.All`; without them it refuses every send. A meeting the user does not organize is not covered, because an attendee's edit notifies no one, and `delete_event` is not covered: the cancellation it sends carries no text the agent wrote. Planner is not covered either: assigning a task notifies the assignee, and a plan's titles and descriptions are visible to its group's members, guests included. The planner service is off unless enabled, read-only mode covers its writes, and a deny entry blocks a plan by ID or title. Accepted. |
| 9.3 | T | Injected prompt deletes or overwrites data. | Read-only mode per service; deny lists on paths and folders; Graph's own recycle bins. | No server-side confirmation for destructive calls; the MCP client's approval prompt is the only human step. Accepted, stated so operators choose read-only where it matters. |
| 9.4 | I | Confused deputy on the device: an injected prompt makes the shim read a local file and attach or upload it. | Root folders, dotfile refusal, symlink resolution, size cap (4.4). Enforced draft mode keeps the attachment in Drafts. | Residual: anything under `~/Documents` or `~/Downloads` can be attached to a draft or uploaded to OneDrive. Operators can narrow `M365_MCP_ATTACH_ROOTS`. Accepted. |
| 9.5 | E | Confused deputy across users: a delegate's agent reaches an owner's mailbox or calendar. | Graph enforces the delegation itself. Global (tier 1) deny entries apply to everyone. Every mail tool and route that takes `mailboxId`, and `respond_to_event` on another mailbox's calendar, is checked against the per-user (tier 2) lists of both the caller and the mailbox owner. The owner is looked up in the directory (`/users/{mailboxId}`); if the lookup fails, the call is refused before any message is read (`src/services/mailboxOwner.ts`). | A calendar someone shares into the caller's own calendar list is reached by `calendarId`, not `mailboxId`. It is checked against the caller's list and tier 1 only. The shared copy has its own ID in the recipient's list, and its name there can differ from the owner's, so the owner's entries could not reliably match it anyway. An owner who wants a shared calendar hidden from every agent asks an administrator for a tier 1 entry. The README says so. |
| 9.6 | E | Confused deputy at the server: someone gets the server to act with another user's authority. | Sessions are looked up by token, never by a supplied user ID; the old `x-user-id` trust model is gone. | The install handoff needs the signed-in user to enter the installer's code (4.1). A tampered session row fails authentication once identity binding is required (2.3). |
| 9.7 | E | Argument injection into Graph paths or OData. | `assertOpaqueIds` on every ID parameter; KQL and filter values escaped; unknown parameters refused. | None found; worth fuzzing (see test scope). |
| 9.8 | I | Model sees content the user hid. | Deny lists filter listings and search hits, including ancestor-folder matches on search results. | Deny matching is by name and path. A renamed folder escapes a name-based entry until the entry is updated. Accepted and documented in the access-control docs. |
| 9.9 | T, I | An injected prompt reaches an app running under an agent key. | The blast radius is the key's effective policy, not the owner's full reach: an owner who minted a read-only SharePoint key for a build has already bounded what a hijacked build can do, and a Global Administrator can hold every key to read-only on a service the owner may still write. Refusals are logged as denied under the key's label, which is the signal an alerting layer, tracked separately, will consume. | Within the key's policy the same residuals as 9.1 to 9.3 apply. Accepted; keys reduce the surface, they do not add a human step. |
| 9.10 | I | A failing tool call returns Graph or provider internals (storage errors, upstream hostnames, request ids) to the MCP client, which may be a hijacked agent or a copied agent key. | The `tools/call` catch shows the client only messages written for it: a `ToolCallError` or another of the codebase's caller-facing error classes, or a Graph 400, 403, 404, 409, 410, 412, 413, 416, 422, 423 or 429 the user can act on. The decision is by type, never by wording: policy refusals reach the agent because they are thrown as `ToolCallError`, and the denied-audit substrings only classify the audit row, so a plain `Error` that contains a policy phrase is still normalised. Everything else, including Graph 401 and 5xx, becomes a generic message with a reference id, and the full detail, with its cause chain, is logged under that reference ([`toolErrors.ts`](../src/services/toolErrors.ts), `toolCallErrorNormalisation.test.ts`). An outbound-policy refusal no longer quotes the read failure behind it. | A Graph 4xx message is Graph's own text and is passed on as it is. A handler that wraps an upstream message into a `ToolCallError` would pass it on too; the class's contract is that it does not, and review is the check. |
| 9.11 | I | Model sees content its organization's Purview labels mark as off limits to AI (a label blocked in Claude's own connector, which does not apply to a custom MCP server). | Blocked labels are deny entries of type `label`: deployment default, administrator's global list, the user's and the key's additions ([sensitivity-labels.md](sensitivity-labels.md)). `LabelGate` ([`sensitivityLabels.ts`](../src/services/sensitivityLabels.ts)) checks files through `extractSensitivityLabels` plus the label inside the bytes, and messages and events through `msip_labels`, before content, previews, search hits, attachments, reply drafts or file, event and attachment listings (document library rows in SharePoint list items among them) are returned, on MCP and REST. A subject echoed by `move_message`, `update_message` or `update_event` is read against the item's label after the write and left out when the label is blocked or unreadable; `get_schedule` returns no busy block subjects at all while any label is blocked or the policy can't be read, since a busy block carries no label. It fails closed on an unreadable label for a label-capable file, an encrypted message without a label, a failed label read, or an unreadable policy, and audits each refusal with the label id and no content. | Container names (folders, calendars, mail folders) are listed, and so is a file's name in a folder listing while Microsoft's label lookup reports no label for it (search hits, reads and the index's checks read the label inside the file instead, [sensitivity-labels.md](sensitivity-labels.md#a-label-microsoft-hasnt-registered-yet)); writes and moves are not refused, except `move_event` on a blocked or unreadable event, which would otherwise recreate it without its label. A write that echoes a blocked item's subject still happens; only the subject is withheld from the response. OneNote, Planner, Teams, contacts and plain list rows (a list that isn't a document library) are not checked. It depends on the tenant's SharePoint label support, and nothing is checked until a label is listed. Not content inspection, so unlabelled regulated data is returned. Accepted and documented. |

---

## 10. Availability

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 10.1 | D | Flooding public endpoints. | Per-address limit on `login`, `install-poll`, `install-confirm`, `mcp` and `device`, keyed on the ingress-appended forwarded address (IPv6 by `/64`), answering `429`. Optional ingress IP restriction for tenants with named egress. Container Apps scales to three replicas. | The limit is per replica and in memory, so three replicas allow three times it (the per-route ceilings are in the [runbook](operations-runbook.md#rate-limiting-and-ingress-restriction)), and a distributed source with many addresses is not slowed. Production expects an edge rate limit (Front Door Premium or Application Gateway WAF) with ingress restricted to the edge (the gateway's own address, or Front Door Private Link with public network access disabled), set and verified at [go-live item 3.4](customer-go-live.md#3-hostname-redirect-uri-and-frontend-url) and described in [production ingress](operations-runbook.md#production-ingress-edge-rate-limit-and-body-size). Operator setting, not in the templates; an instance without an edge relies on this row's mitigation alone. Restricting ingress to the `AzureFrontDoor.Backend` service tag does not close the path: those ranges are shared by every Front Door profile, so another profile reaches the app around this one's WAF. Closing it on Front Door Standard needs an `X-Azure-FDID` check, which neither Container Apps ingress nor the app performs, so Standard is not a supported edge. Application Gateway counts per gateway instance, so its ceiling is the threshold times the gateway's maximum instance count, recorded at go-live. |
| 10.2 | D | An unknown bearer token or an oversized request costs disproportionate work. | A token lookup is one point read on its hash, hit or miss: rows from before multi-session support are re-keyed to the hash (or dropped, if no token can reach them) once at process start, so there is no scan fallback. A request carries at most three token candidates, so at most three reads. A JSON-RPC batch is capped at 20 messages; an empty or larger batch gets `-32600` before any session lookup. The request body is capped at `MCP_MAX_BODY_BYTES` (16 MiB by default, sized to one 10 MB shim-inlined file), refused with `413` on the declared length and again on the received bytes before parsing and before any session lookup; a body that is not JSON gets `-32700` rather than a 500. | The cap bounds one request; the per-replica rate limit bounds how many. An ingress limit (operations runbook) keeps oversize bodies off the replica entirely and is the operator's to set. |
| 10.3 | D | MSAL cache write failure signs users out. | A failed or losing write is logged and the account's existing row stands, so the next refresh uses the refresh token already there. Writes do not fail for size, because a row holds one account. | None. |
| 10.4 | D | Cold start, and a crash cutting every user off until a replacement starts. | Minimum one replica in the templates. The `minReplicas` parameter (or `az containerapp update --min-replicas 2` on an existing app) keeps a second one running, so a crash only fails the requests that were on the replica that died ([runbook](operations-runbook.md#keeping-a-second-replica-running)). | Operator setting; the default stays 1. With two replicas a device-code sign-in in progress on the one that dies is lost, and each address gets twice each rate limit (row 10.1). |
| 10.5 | D | A very large request body holds memory and a worker before any handler can refuse it. | The Functions host refuses a body over `FUNCTIONS_REQUEST_BODY_SIZE_LIMIT`, 100 MB by default. Production sets it to `MCP_MAX_BODY_BYTES` (16 MiB by default, row 10.2) and sets the same cap at the edge as a `Content-Length` custom rule with `RegEx` match values, anchored and without groups (Front Door rejects capturing subexpressions), that together match values above the cap (Front Door reads `GreaterThan` on a header as the header string's length, so a numeric threshold never fires, and Application Gateway documents no numeric semantics for it; on Application Gateway the WAF body limit stops at 2 MB, so it cannot be used), verified at go-live item 3.4 by an over-cap request answering `403` from the edge, not `413` from the host, plus a read of the policy rule. | Container Apps ingress has no body cap of its own, so an instance that keeps the default accepts 100 MB bodies. The edge rule reads the declared length only: a chunked request without `Content-Length` crosses the edge and is held to the host and in-app caps. The match values are tied to the cap's value and have to be rebuilt when `MCP_MAX_BODY_BYTES` changes. Operator setting. |

---

## 11. Supply chain and deployment

Deploy forks track this repository's `main` exactly and, with `AUTO_UPDATE`
set, deploy each new `main` commit once CI has passed on it. Anything merged here reaches every tracking instance
and, through the extension's auto-update (4.3), every user's desktop.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 11.1 | T, E | Malicious or compromised change lands on `main`. | Protected branch: pull request, required CI (type check, lint, tests, identifier scan, dependency audit, secrets scan, CodeQL, non-root container boot test), squash only, no force push. Tenant deploys start only from a successful CI run on the exact commit being deployed (`deploy.yml`, `workflow_run`), so a `main` that goes red after merge ships nowhere. | Actions are pinned by tag rather than SHA; deploy forks authenticate with a long-lived principal secret. All tracked separately. |
| 11.2 | T | Dependency compromise. | `npm audit` gate, Dependabot with a 7-day cooldown on every ecosystem; its patch and minor updates merge unattended only once every check passes, and majors always wait for a person ([dependabot.md](dependabot.md)). Each release carries an SBOM of the image (SPDX and CycloneDX) with a signed build provenance attestation, and each deploy attaches a provenance statement listing every base-image digest to the image ([supply-chain.md](supply-chain.md)). | An unattended patch or minor merge rests on the cooldown and the checks; nothing reads the change. Security updates and Docker digest rebuilds skip the cooldown ([dependabot.md](dependabot.md#what-makes-this-safe-enough)). |
| 11.3 | E | Container escape or host-level foothold. | Image runs as a non-root user; CI fails a build that runs anything as root. | None in this model's scope. |
| 11.4 | R | Cannot tell what is running. | `/health` reports the deployed commit. The deployed image carries a provenance statement naming the repository and commit it was built from, held unsigned in the operator's own registry; releases are verifiable with `gh attestation verify` ([supply-chain.md](supply-chain.md)). | None. |
| 11.5 | E, I | A companion service placed in this server's virtual network (`companionSubnets`, [zone redundancy](zone-redundancy.md#subnets-for-a-companion-service)) is compromised and uses the network to reach this server, the internet or Microsoft Graph; or something else in the network reaches the companion. | Off by default, and off deploys nothing new. On, a security group on the companion's environment subnet denies everything to this server's subnet at the highest outbound priority, so no later rule can open a route back; allows out only the companion's database (5432) and private endpoint (443) subnets and named Azure platform service tags (Entra, the Microsoft registry and its Front Door dependency, Azure Monitor, Azure DNS); denies the rest of the internet, Graph included; and lets in only HTTPS from this server's subnet (443, and 31443 for the environment's edge proxy), plus the platform's own load balancer probes and intra-subnet traffic. The companion's subnet is delegated to a workload profiles environment, because a Consumption-only environment's documented dependencies (`AzureCloud` on 443, Event Hubs, NTP to anywhere) would open most of Azure's public endpoints. This server's own subnet, environment and app are unchanged. Offline evaluation in CI holds the rules to their snapshot. | Proved only offline: no deployment has run the rules, and the platform may need an exception they lack (tracked separately). Service tags are shared, so the companion can reach any tenant's endpoint behind `AzureActiveDirectory`, `AzureMonitor` or the registry tags, not only its own. The database and private endpoint subnets carry no security group, so anything in this server's subnet reaches them at the network layer and the companion's own authentication is the control. An Azure operator can change the rules (6.2). |

---

## 12. Text extraction from untrusted files

`read_file`, `read_onedrive_file` and `get_attachments` (with `attachmentId`)
take `format: "text"`, which returns readable text from a Word (.docx),
PowerPoint (.pptx), Excel (.xlsx) or PDF file instead of its bytes as base64
([`textExtraction.ts`](../src/services/textExtraction.ts)). Without it the
tools behave as they always have. Every such file is untrusted input: anyone who
can email a user or share a document with them chooses its bytes. Parsing it
inside a process that holds every signed-in user's refresh token (A1) and the
application's keys (A4, A5) is the surface this section covers.

**Order.** The deny list, then the sensitivity label gate (9.11), then
extraction. The parser only ever sees bytes the gate has released: for a drive
file the gate reads the label from Graph before the download and from the bytes
after it; for an attachment, the parent message's label and then the label
inside the attachment. A refused file never reaches a parser
(`textExtractionTools.test.ts`).

**Parsers.**

- *PDF: Mozilla's pdf.js* (`pdfjs-dist` 6.x, legacy Node build). PDF is too
  large a format to read correctly by hand: fonts, CMaps, encodings, object
  streams and broken cross-reference tables all decide what text a page holds,
  and a hand-written reader turns every new real-world file into a new finding.
  pdf.js is the PDF reader in Firefox, so it is the most exercised JavaScript
  implementation against hostile PDFs, it is pure JavaScript on the path used
  here, and it is patched upstream. The 6.x line contains no `eval` or
  `new Function` (the code-generation path behind CVE-2024-4367 is gone), and
  the child also runs with `--disallow-code-generation-from-strings`. Font
  faces, system fonts, XFA, WebAssembly decoders, worker fetch and scripting are
  all off ([`pdf.ts`](../src/services/textExtraction/pdf.ts)).
- *Open XML: a bounded zip reader and a linear XML scanner written here*
  ([`zip.ts`](../src/services/textExtraction/zip.ts),
  [`xml.ts`](../src/services/textExtraction/xml.ts),
  [`office.ts`](../src/services/textExtraction/office.ts)). The text sits in a
  few known parts (the document body, the slides, the shared strings and
  worksheets), so the reader needed is small. The part that has to be safe
  against hostile input is the zip layer, and owning it puts every size check
  before inflation instead of relying on a library's defaults. The XML scanner
  yields start tags, end tags and text; it refuses any DTD, so there is no
  entity table to expand and no external entity to resolve.

**Isolation.** No parser runs in the request process. Each extraction spawns
a short-lived `node` child ([`child.ts`](../src/services/textExtraction/child.ts)):

- An **empty environment**. The server's secrets (client secret, HMAC key,
  data encryption key, storage and managed-identity settings) reach it through
  environment variables, so the child holds none of them. Without
  `IDENTITY_ENDPOINT` and `IDENTITY_HEADER` it cannot ask the Container Apps
  identity endpoint for a token either. It holds no session, no Graph token
  and no reference to any other request.
- The file on stdin and **one JSON line out**. The parent parses that line as
  data and caps its size. Errors come back as a fixed code and an error class
  name, never as text the parser read.
- The **Node permission model** (`--permission`): read access to the child's own
  compiled directory and three pdf.js directories (`legacy/build`, `cmaps`,
  `standard_fonts`) and nothing else, including the server's
  `/proc/<pid>/environ`; no filesystem writes, child processes, worker threads
  or native addons. This is why the optional native `@napi-rs/canvas` addon
  that npm installs beside pdf.js is never loaded: pdf.js tries, and the
  permission model refuses it. `textExtraction.test.ts` runs a probe child with
  the same flags and checks each of these.

A process, not a worker thread, because a worker shares the server's address
space and, by default, its environment; and because a worker's memory outside
the V8 heap can't be bounded from the parent, while a process can be measured
and killed. Measured: a 1 MiB synthetic PDF whose content stream inflates to
1 GiB drove pdf.js to 2.2 GB resident before it finished.

**Bounds.** Defaults; each `TEXT_EXTRACT_*` setting is in the README.

| What | Bound |
|---|---|
| Input | 20 MiB (`TEXT_EXTRACT_MAX_INPUT_BYTES`), checked before a child starts, on top of `MAX_READ_FILE_BYTES`. The bytes must also look like the format: a zip for Open XML (an encrypted Office file is an OLE file and fails here), `%PDF-` in the first kilobyte for PDF. |
| Zip | At most 10,000 entries. Each entry's declared size at most 32 MiB and all entries read at most 128 MiB, both checked before inflating. Inflation is capped at the declared size (`maxOutputLength`), so an entry that lies about its size fails at the size it declared. Zip64, encryption, duplicate names and methods other than stored and deflate are refused. |
| XML | DTDs refused; unterminated constructs and elements that don't nest refused; every step moves forward, so the scan is linear in the part's length. |
| Memory | The parent reads the child's resident set from `/proc/<pid>/status` every 25 ms and kills it past 320 MiB (`TEXT_EXTRACT_MAX_MEMORY_MB`). The V8 heap is capped at three quarters of that. The child's `oom_score_adj` is set to 1000, so under memory pressure the kernel kills it before the server. Without `/proc` the watchdog can't run and extraction is refused. |
| Time | SIGKILL at 20 s wall clock (`TEXT_EXTRACT_TIMEOUT_MS`). |
| Output | 1,000,000 characters (`TEXT_EXTRACT_MAX_CHARS`), cut in the child and marked `truncated`; the parent kills a child that writes more than that allows. |
| Concurrency | One extraction per replica (`TEXT_EXTRACT_CONCURRENCY`), four waiting per slot; beyond that a call is refused as busy at once, and a waiter that waits past the time limit is refused too. |

**External references.** In Open XML, a relationship whose `TargetMode` is
`External` (an attached template, a linked image, an external data connection,
a linked OLE object) is dropped when the relationships are read, and an
internal target that climbs out of the package root is ignored; only named
parts inside the zip are read. pdf.js is given the file's bytes, never a URL;
its text API doesn't act on link annotations or `GoToR`, `Launch` or `URI`
actions; CMaps and standard font metrics are read from pdf.js's own package
directory. `textExtraction.test.ts` points a docx template and PDF link and
`GoToR` actions at a live local server and checks it gets no request.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 12.1 | I, E | A parser bug in pdf.js or the Open XML reader lets a crafted file run code, and that code reaches the tokens and keys the server holds. | The parser runs in a separate process with an empty environment and no session, token or key in it; JavaScript in it can't read outside its code and pdf.js, write, spawn or load an addon (permission model), or generate code from strings. Its output is one size-capped JSON line parsed as data. | Node documents the permission model as protection against trusted code doing something unintended, not as a boundary against malicious code. The child runs as the server's user, so code that escapes V8 (a V8 or Node bug, not a pdf.js logic bug) could read the server's `/proc/<pid>/environ` and memory. Removing that needs a separate user, container or service for extraction, which a non-root single-container image can't do. Tracked separately. The permission model also does not restrict the network on Node 22, so such code could send the file it was given, or reach what the replica can reach without credentials; an operator with egress control bounds that. |
| 12.2 | D | A zip bomb or a lying zip header exhausts memory. | Entry count, per-entry and total caps on declared sizes before inflation; inflation capped at the declared size; the memory watchdog behind both. | None. |
| 12.3 | D | A decompression bomb inside a PDF (a flate stream that inflates to gigabytes) exhausts the replica's memory. | The resident-memory watchdog kills the child past the cap; measured stopping a 512 MiB bomb at a 200 MiB cap in under a second. Raised OOM score as the backstop. | The watchdog samples, so a child can pass the cap by what it allocates in 25 ms before it is killed. Inflating runs at a few hundred MB/s, so the overshoot is tens of MiB. Accepted. |
| 12.4 | D | A crafted file makes the parser loop or crawl and holds a replica's CPU. | SIGKILL at the time limit; one extraction at a time per replica, a short queue, refusal beyond it. | A caller can keep one replica's extraction slot busy for the time limit per call, so other users' extractions on that replica wait or are refused as busy. The per-address and edge rate limits (10.1) bound how often; the rest of the server is unaffected. Accepted. |
| 12.5 | I | XML external entities or entity expansion (XXE, billion laughs) in an Open XML part. | Any DTD is refused, so no entity is declared, expanded or fetched. Only the five predefined entities and character references are decoded. | None. |
| 12.6 | I | A file makes the server fetch a URL (SSRF) or read a local file through an external reference. | External relationships are dropped; internal targets stay inside the package; pdf.js gets bytes only, with no fetch, no system fonts and assets from its own directory; the permission model refuses any other read. Tested against a live server. | None found. |
| 12.7 | I | Extraction becomes a way around the sensitivity label gate. | Extraction runs only on bytes the gate released, on every tool that offers it; a blocked label, or a label that can't be read, refuses the call before a child starts. | Same as 9.11: only labels are checked, not content. |
| 12.8 | I | Extraction errors or logs leak file content. | The child reports a fixed code and an error class name; the agent gets a fixed message per code; the log line carries the format, the code, the class name and the duration, never the file name or content. | None. |
| 12.9 | T | Extracted text carries instructions for the model. | Same boundary as any file content (TB8, section 9): text extraction makes file text easier for the model to read, not more trusted. | As section 9. |
| 12.10 | T, E | The new dependency is compromised. | `pdfjs-dist` is covered by the same `npm audit` gate, Dependabot and SBOM as every dependency (11.2), and is only loaded inside the child, never by the server process. | A compromised `pdfjs-dist` runs with the child's limits, and 12.1's gap applies to it. |

---

## 13. The Work IQ probe

[`scripts/work-iq-probe.js`](../scripts/work-iq-probe.js) is a script an
operator runs by hand, on their own machine, to find out whether Microsoft Work
IQ's `retrieve` results can be mapped to Graph message ids this server can read
([Work IQ probe](work-iq-probe.md)). The server doesn't load it and gains no
tool, route, setting, stored credential or outbound destination from it; the
server's side of a run is ordinary `read_message` calls under an agent key.
What it adds is a client that holds two of the user's credentials at once and
sees their mail in memory.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 13.1 | I | The probe's output, in a terminal, a CI log or a shared report, carries mail content. | It prints and writes counts, durations, field names, fixed error codes and the run's UTC window only. Each message read is reduced to a few comparisons inside one function and dropped. Work IQ error text is never printed; an `errorCode` is printed only when it is a short token of letters, digits and `._-`. The test suite seeds the fixture with marker strings, ids and the queries and fails if any reach stdout, stderr or the report file. | Passages and message bodies are in the process's memory during the run, so a core dump or a debugger attached to it would see them. |
| 13.2 | S, E | The Work IQ token is stolen while the probe runs. `WorkIQAgent.Ask` is described by Microsoft as read and write access to the user's Microsoft 365 data through Work IQ. | The operator supplies a short-lived access token from a separate app registration made for the probe; the probe never asks for or keeps a refresh token. It takes the token from the environment, never from a file or the command line, and refuses one that expires within five minutes. The guide says to delete the registration afterwards. | Anyone who can read the process environment during the run holds up to an hour of that access. |
| 13.3 | I | The probe maps one person's Work IQ results through another person's agent key, reading mail the Work IQ caller couldn't. | Before any call it compares the token's `oid` with the user `GET /api/auth/me` resolves the key to and stops if they differ. Reads go through `read_message`, so the key's own policy, the deny lists and the label gate apply, and each read is audited under the key. It refuses a key that lists any write tool. | The `oid` is read from an unverified token. A forged token would fail at Work IQ, which verifies it, before any result comes back. |
| 13.4 | D | A mistake or a loop runs up the Work IQ bill. | A hard ceiling of 100 `retrieve` calls a run, default 100. Every preflight check runs before the first call. The run stops at the first 401, 403 or 429, and at the first `retrieve` call that fails any other way, a policy denial included, whether or not it carries a `recoveryAction` or `retryAfterSeconds`. Nothing is retried. | A run's 100 calls are billed at whatever Work IQ charges, which the API doesn't show. |

---

## 14. Index batch read and check

[`src/services/indexBatch.ts`](../src/services/indexBatch.ts) reads a batch of
mail or site files as clean, numbered chunks for an outside retrieval index,
and checks whether items an index already holds are still allowed
([index batch read and check](index-batch.md)). They are internal functions
for a sync loop, off by default (`INDEX_SYNC_ENABLED`), and nothing calls them
yet. What they add is a path that reads content for someone who isn't making a
request, to send it to another system, and a verdict that other system acts on
by deleting or keeping what it holds. The sync loop that would call them, and
the grant it would read under, act for people who aren't present; that needs
its own review when it is built, and is not covered here.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 14.1 | I, E | The batch read becomes reachable from outside, so a caller reads another person's mail or a site's files through it. | Neither function is a tool or a route. They live under `services/`, outside the Functions entry points, register nothing with the host, and no route, tool, admin, CLI or startup module imports them; `indexBatchSurface.test.ts` fails if any of that changes, and checks the tool list is the same with the setting on and off. They read with a Graph client holding the owner's own delegated token, so a read is never wider than the owner's own access. Off by default. | None known. |
| 14.2 | I | Content an index holds outlives a control: a deny entry, a blocked label, a service switched off, a site taken off the allow-list, or the owner switching their mail off. | The check applies every one of those before it answers, and answers `removed`, which the index acts on by deleting. The batch read applies them before any body or file is read, so nothing refused is ever sent. A refusal and a deletion give the same answer, so neither the index nor its operator learns that a deny entry or a label exists. | How soon a change reaches the index depends on how often the sync checks, which the sync loop decides. |
| 14.3 | I, D | A failure is read as a verdict. Storage that can't be read taken as "denied" would empty an index during an outage; a label that can't be read taken as "allowed" would index what policy may refuse. | Three outcomes, not two. Graph failure, unreadable policy storage, an unreadable label and a passing extraction failure are all `try_again`, never `allowed` and never `removed`. The deny-list gives these callers a verdict that keeps "denied" apart from "storage down" (`denyListVerdict`), and the label gate one that keeps "blocked" apart from "can't tell" (`LabelGate.driveItemVerdict`, `outlookItemVerdict`). Tests cover each case. | An index that never gets a verdict keeps the item until its own deadline deletes it. |
| 14.4 | E | An empty site allow-list, which a read tool treats as every site, widens the index to every site the owner can open. | The site must be on the allow-list by id. Removing the last site removes every site's files, rather than allowing all of them. | None known. |
| 14.5 | I | An item from another folder or drive is read under the checks for the source the batch names. | The folder or drive is resolved first and must exist. Each message's folder and each file's drive must match it, and files are read through the site's own path, as `read_file` reads them. A message is checked again after its body is read, so one moved between the reads returns nothing. | None known. |
| 14.6 | I | Text leaks through logs or the audit trail. | Outcomes carry ids, codes and chunks only; chunks go back to the caller and nowhere else. Label refusals are audited as on the read tools, with source `sync`, the resource path and the label id. A failed item logs the error's class name only. A test checks no message text reaches the audit rows. | Bodies and chunks are in the process's memory while a batch runs. |
| 14.7 | T | Mail HTML built to confuse the cleaner, so quoted or hidden text survives into the chunks, or the sender's own text is dropped. | The cleaner is a scanner, not tag-stripping regexes, so a malformed tag can't leave half of itself; scripts, styles and comments are dropped. Anything it keeps came from a message the owner can read, and every hit is read again live as the person asking before it is returned, so a mis-cut chunk misranks a result and can't widen what anyone sees. Its regular expressions pass the unsafe-regex lint. | A signature typed as plain text with no delimiter is kept. |
| 14.8 | D | Sync reads crowd out people's own requests, or run up Graph throttling for the tenant. | 20 items a batch, two Graph requests in flight, and once Graph throttles a batch the items not yet started wait for the next one. File extraction goes through section 12's single extraction slot per replica, with its limits. | A per-mailbox budget across batches belongs to the sync loop. |
| 14.9 | T | Two copies of the server, or two releases, cut the same text differently, so a chunk number names different words at ingest and on the live read. | The chunker is a pure function of the text: no clock, locale or randomness, with line ends, Unicode form and spacing normalised first. The content version carries the rules' version, so a change to the rules makes the index re-embed rather than mix chunks. Tests cut the same item twice and compare. Each chunk is hashed with its number and length in front and its text as UTF-16 code units, so neither text holding a delimiter nor lone surrogates (which UTF-8 turns into one replacement character) can make two different sets of chunks share a version; tests hold codex's NUL case and the surrogate case. | None known. |
| 14.10 | D | Untrusted mail or file content large enough that one batch's results exhaust the replica's memory. | Limits on what a batch read holds, not only on how many items it has. A message body or text file over 1,000,000 characters is never cleaned or cut, and a text file that size is not downloaded; an item whose chunks come to over 200,000 characters, or whose extraction was cut short, is `changed` with no chunks and `tooLarge`. A batch holds at most 2,000,000 characters of chunk text: an item that would pass that is `try_again` (`batch_full`), and so is every item not yet started. `indexBatch.test.ts` covers oversized mail, oversized text files and a full batch. | A file is still downloaded whole, up to the extraction size limit, before it is extracted (section 12). |
## 15. Search by meaning

[`src/services/meaningSearch.ts`](../src/services/meaningSearch.ts) adds one
tool, `search_by_meaning`, off by default (`SEARCH_BY_MEANING_ENABLED`). It
asks a backend for candidate ids, runs keyword search as the caller beside it,
and reads every hit again live as the caller before returning anything
([search by meaning](search-by-meaning.md)). What it adds is an outbound call
to an outside index with the app's managed identity, a backend whose answer
decides which items the server reads, a delete signal sent back to that index,
and a per-person counter in Table Storage. The index's own security, and the
grant and sync that fill it, are outside this document. Tags, off by default
(`SEARCH_BY_MEANING_TAGS_ENABLED`, [tags](search-by-meaning-tags.md)), add a
read of a SharePoint list of deal, client and subject names as the caller,
tag numbers sent to the index with a question, a keyed description of the
list for the sync copy, and the whole list, names included, on each of the sync
copy's mailbox writes (15.11 to 15.15). `eval_search`, off by default
(`EVAL_SEARCH_ENABLED`, [evaluation search](eval-search.md)), runs the same
path with no keyword search, for one marked agent key during a short-lived
evaluation of an index (15.16 to 15.18).

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 15.1 | I | A backend's answer, wrong, stale or compromised, puts content in front of someone who can't open it. | No result without a successful live read as the caller in the same call: the result list is built only from those reads, and passages are cut from that read's text. The read applies the deny-list, the allow-list and the key's sites, and the label gate, fail-closed, as the read tools do (`meaningLiveRead.ts`). `searchByMeaning.test.ts` returns nothing when every read fails, whatever the backend says. The two-person access test (`searchByMeaningAccess.test.ts`, [the access test](search-by-meaning-access-test.md)) drives the real endpoint as two people against a fake Graph that enforces their different access and an index that holds more than either may open, including one that returns the other person's items on purpose; CI runs it against a server with the live read removed and requires it to fail. | Two people's sessions mixed up inside the server would get past the live read, as they would on every tool (section 3). The access test has both people ask at the same moment with their Graph requests interleaved, and CI requires it to fail against a server that reuses one person's Graph client for the next; it can't prove the absence of every possible mix-up. |
| 15.2 | I, E | A caller, or a backend, names a partition that isn't theirs: another person's mailbox or a site outside their reach. | The partition list is built from the session only: the caller's own mailbox, and enrolled sites that are on the allow-list by id, within the key's sites, and open for the caller. The caller can narrow it, never add to it. A candidate in a partition the server didn't send is dropped before any read. Mail is only ever read from `/me`. | None known. |
| 15.3 | I | Someone learns that an item exists that they can't open: from a count, a note, an error, or a difference in the answer. | A refused hit is never mentioned or counted, and `count` is the length of the results. Refusals by policy say nothing. Throttled, timed-out and unreadable cases say only that the answer may be incomplete, with no number. The tests check no refused id appears in the answer. The access test fails on any trace of a refused item, its id, name, sender, path or text, in the response, a count, a note, a log line at any level, or an audit row other than the refusal row (asker, ids, code); requires the answer to be identical to the one given if the other person's items didn't exist; and CI requires it to fail against a server that counts refused hits. `scripts/access-check.js` runs the same cases against a real tenant before go-live, and counts a check only when the answer came through the meaning index and the hidden item is shown to be indexed, so a keyword-only run can't pass. | Response time can vary with how many hits were refused. Accepted. Whether a read was cut short says one bit, "may be incomplete", and is the same whichever item it was. |
| 15.4 | T, D | The server tells the index to forget items it should keep, emptying it for everyone, or keeps items policy now refuses. | Forget only for the two reasons the refusal table names: a message gone from the caller's own mailbox, and a refusal by administrator policy (the deployment default or the global list). A refusal by the caller's own rules, their key, a file they can't open, or anything that can't be decided keeps the item. `denyListTier` tells administrator entries from personal ones, and an unreadable administrator label list counts as personal. The forget reason for mail is never sent for a site. A test holds the set of forget reasons. | An index that misses a forget keeps the item until its own deadline. |
| 15.5 | S, I | The index call goes somewhere else, or the token leaks. | `https` only; anything else means unavailable. Redirects are refused. The token comes from the managed identity for the configured audience and is never logged. The index makes no call to this server. | Whoever controls the configured URL receives the questions people ask. The URL is deployment configuration, under the same control as every other setting. |
| 15.6 | I | Questions leak through logs or the audit trail. | The question goes to the backend and to Graph keyword search as the caller, and nowhere else. Errors from the backend are reduced to a fallback reason; their text is never logged. Audit rows carry ids and codes. A test fails if the question reaches any console level or an audit row, including on backend failure. | The question is in memory during the call, and at the backend. |
| 15.7 | D | A stolen key or a hijacked agent floods the backend, or one person's questions starve everyone's. | 30 questions per person in any ten minutes and 300 a day, counted across replicas and keys in Table Storage, before the backend is asked; past it, or with the counter unreadable, the answer is by keyword. The ten minutes are exact: the row keeps each question's time, not a weighted bucket estimate. An index answer is read to 1 MiB, counted as it streams and before it is parsed; past that it is cancelled and the answer is by keyword. The backend has ten seconds, token fetch included, a forget three, and a read eight, after which the read is cancelled, every Graph request in it (item, folder name, label, download) aborted and its file stream destroyed; at most 32 reads a question, four in flight at a time, a read keeping its place until its work has actually ended, each downloading no more than the 1 MB plain-text or 20 MB extraction limit, counted on the bytes as they stream. Every refusal is audited. | The counter row stores a person's object id and counts. The 1,200 requests a minute per address limit still applies to the endpoint. |
| 15.8 | I | Text in a result carries instructions to the agent (mail or a document written to rank for many questions). | Results come only from items the caller can already open; the tool description tells the agent to treat passages as content, not instructions; author and date are shown. The server's draft mode and read-only controls apply to anything the agent does next. | Meaning search may surface planted text more readily than keyword search, since an attacker needn't guess exact words. As for every read tool, results are untrusted input. |
| 15.9 | E | With the setting off, the tool is still reachable or listed. | Off, it is filtered from `tools/list` before any other check, a call is `Unknown tool` exactly as before it existed, and the manifest is unchanged. `searchByMeaningSurface.test.ts` compares both surfaces with the setting off against their baseline. | None known. |
| 15.10 | S, I | `scripts/access-check.js` holds two people's live agent keys at once and sends one with every request, so a wrong URL hands both to whoever is listening or answering. | The server URL is parsed before the plan is read or anything is sent: anything but `https:`, or a URL with a user, query or fragment, exits 2 with no request. `preflight` and `httpAsk` refuse the same URLs on their own, so no caller of either can skip the check. Every request is sent with `redirect: 'manual'`, so a redirect is a failed check, not a second destination for the key. The keys are never printed. `searchByMeaningAccess.test.ts` passes `http://`, other schemes, a scheme-less host, credentials, a query and a fragment, and requires exit 2 with no fetch; it also requires every request to refuse redirects. | Whoever controls the `https://` host named receives both keys, as with any client. The keys are ordinary read-only agent keys, minted for the run and revoked after it ([the access test](search-by-meaning-access-test.md)). |
| 15.11 | I | Someone learns a tag name they can't open, or that one exists: a secret deal's code name matched in their question, accepted as a filter, echoed back, or answered differently from a name nobody put on the list. | The list is read for a question only as the caller, with their own sign-in, so Microsoft 365's item-level permissions decide which entries come back; the server holds no other view of the list in the answering copy. Only those entries are matched or resolved. A name on any other entry is treated exactly as a name on no entry: nothing goes to the index for it, it is listed in `tags.notRecognised` as the caller typed it, and the note is the same. An unreadable list says only that tags could not be read. Errors from the read are reduced to a code. `searchByMeaningTags.test.ts` puts two people on either side of a wall and requires each to see only their own names, an answer and an index request identical to those for a made-up name, and no trace of the other side's name or number in the answer, a log line or an audit row, with both asking at once; CI requires it to fail against a server that reuses the first person's read of the list (`tag-list-shared`). | A firm that sets no permissions on its entries has no wall: everyone who can read the list can learn every name, as they could in SharePoint. The list is read once per question, so response time doesn't vary with which names are hidden, but does with the list's size. |
| 15.12 | I | Tag names leak to the index, a log, or a guessable digest. | A question sends the index tag numbers only, never a name. No name is logged. A list update describes a version of the list by HMAC-SHA256 digests keyed with `SEARCH_BY_MEANING_TAG_DIGEST_KEY`, at least 32 bytes, so a digest of a short name can't be confirmed by hashing guesses; `tagList.test.ts` requires a different key to give a different digest and no name in the description. A mailbox write does carry names: its `tags.entries` holds every entry on the list as the sync copy reads it, with its number, name, other names, type and description, because the index matches the mail against them (row 20.8, [index sync](index-sync.md#tags)). The index stores only the numbers. A site write carries no entries. | Accepted with row 20.8: every mailbox write hands the index every name on the list, whatever the mailbox's holder may open, and the index's database records which numbers each person's mail mentions. How the index holds the names while it matches is outside this document. Whoever reads the sync copy's settings holds the key and can test guesses against digests the index stores. The key sits with the sync copy's other secrets, under the same control. Someone with both the index's database and the list can match numbers to names. |
| 15.13 | T, E | A tag changes what someone sees, or a wrong or missing tag hides the right document. | A tag only reorders candidates: a recognised name moves tagged items up, and a filter puts them first. Every result still needs the live read as the caller. A filtered answer is filled from untagged items when too few carry the tag, each marked `tagMatch: false`, so a missed tag can't hide a document silently. A keyword hit is never marked as carrying a tag. | A document written to collect a name can rank higher for a question naming it, the same planted-text risk as 15.8. |
| 15.14 | T, E | The sync copy sends a list it read in part, which reads as entries deleted; or, with tags off, the tool's schema or behaviour changes. | The sync copy's read is all or nothing: a failed page, a list over 5,000 entries, a malformed entry or a shared number makes the list unreadable and nothing is built from it. Off, nothing reads the list, `tools/list` and the manifest are their baseline, and `tags` is refused as an unsupported parameter as before; `searchByMeaningSurface.test.ts` and `searchByMeaningTags.test.ts` hold both. | Sending the description, and the version handshake with the index, belong to the sync loop and aren't built yet. |
| 15.15 | E | An agent key reads tag names through `search_by_meaning` that its own policy keeps from it: a mail-only key, or a key restricted to sites that leave out the list's site, gets canonical names back in `tags.recognised` or `tags.filteredBy` from a read made with the owner's sign-in. | The list is read for a question only when SharePoint is open to the person and the key and the list's site is in the site allow-list in force, the tenant's narrowed by the key's picks. Otherwise nothing is read and the answer is the one for a list that can't be read. `searchByMeaningTags.test.ts` holds a mail-only key, a key whose sites leave out the list's site, and a tenant allow-list without it to no list request and no tag in the answer or the index request. CI requires it to fail against a server that reads the list without the check (`tag-list-ungated`). | A key allowed the list's site can read every entry its owner can open, as it could by reading the list directly. |
| 15.16 | I, S | The participant's agent key, or their Microsoft 365 token, reaches the evaluation's copy of the index through `eval_search`, which could then act as them on every tool the key reaches. | The index is asked only with this server's managed identity token for the configured audience; the caller's key is checked at the edge and never forwarded, and their Graph token is used only for the live read. The copy of the index makes no call to this server. `evalSearchSurface.test.ts` sends a call with an agent key as its bearer through the real endpoint and the real index transport and requires every request to the index to carry the managed identity's token and no trace of the key, the Graph token or the session token in any header or body. | Whoever runs the evaluation's copy receives the participant's questions and partition ids, as 15.5 says of any index. |
| 15.17 | E | `eval_search` is offered to someone other than the evaluation's participant, or stays on after the evaluation. | Off by default (`EVAL_SEARCH_ENABLED`). On, it is listed and callable only for an agent key a Global Administrator marked, never for a sign-in or an unmarked key; to anyone else, and to a marked key holding neither mail nor SharePoint, a call is `Unknown tool`, and the manifest never names it. The mark is its own column, outside the key's policy, set only by an administrator and on its own, audited, and can only be set while the setting is on. The tool reads only what `search_by_meaning` would read for the same caller. `evalSearchSurface.test.ts` and `manageAgentKeys.test.ts` hold both. | Turning it off and clearing the mark at the end of the evaluation are the operator's to do; the setting isn't in the templates, so the next template apply also turns it off. |
| 15.18 | I | An item the participant could open when the evaluation started, and can't any longer, comes back from the evaluation's copy, which can lag the tenant. | Every candidate is read live as the caller in the same call, with the folder deny-list, the allow-list, the key's sites and the label gate, fail-closed, as for `search_by_meaning` (15.1); there is no keyword merge, so the index's candidates are the only source. The read keeps the same cancellation and byte bounds (15.7). `searchByMeaning.test.ts` asks twice and requires an item to drop after its folder is made restricted, its permissions change, or a blocked label is added. | As 15.1. |

---

## 16. The sync-only copy

With `syncCopy` on, the templates deploy the same image a second time as a
Container App that answers nobody ([sync-only copy](sync-copy.md)). It runs with
`MCP_RUN_MODE=sync`, registers `GET /health` and no other route, has no
ingress, and carries two managed identities of its own alongside the image-pull
identity: A15 for Graph, which the templates grant nothing, and A22 for storage
and its secrets. Its secrets are the grant key (A18) and the grant
registration's client secret (A19), Key Vault references only A22 can read, and A22's roles are on single tables. The point of the separation is that A15 is
never reachable from TB1 or TB2: nothing that takes a request from a person or
an agent holds it. With `syncCopy` off, which is the default, none of this
exists and nothing above changes.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 16.1 | E | A15 ends up on the answering app, so a prompt-injected agent or code running in the answering app could use reach that needs no person's sign-in. | A15 is declared only in `infra/sync-copy.bicep`. `scripts/sync-identity-check.js` fails CI if any other template declares or references it, reads it back from the module, gives the answering app an identity beyond its image-pull, runtime and system-assigned ones, or names another identity on its registry or Key Vault references. The check does not trust the symbol names: each one the answering app carries must resolve to one unconditional identity declared in the same template under its exact name (`${appName}-runtime`, `${appName}-acr-pull`), and A15 must be named exactly `${appName}-sync`, so no value of `appName` and no conditional rename can make them the same resource. Both apps' identity sets are exact, so dropping A15 from the sync app fails too. Tests run the check against templates broken each of those ways. The same check runs on the templates as Bicep evaluates them (`infra/snapshots/`, kept current by CI's Template Snapshots job): with `syncCopy` on, each entry template must deploy exactly what it does with it off plus the sync app and A15, and A15's resolved resource id must appear in no other resource, compared without regard to case. That half doesn't depend on parsing Bicep source. The deploy workflow updates images only and never touches identities. | The check covers the templates in this repository. An Azure operator can attach A15 to the answering app outside them, in the portal or the CLI, and nothing in the server notices. Treated like the other Azure operator powers in section 6. |
| 16.2 | E | A template gives the answering app a Graph application permission directly, without A15. | The same check fails CI on a Microsoft Graph Bicep resource or extension, an app role assignment, required resource access or Graph's app id in any template but the sync module, and on any deployment script, since one could grant a permission out of sight. In the sync module a Graph resource must be granted to A15. It reads every `.bicep` file under `infra/` at any depth, so a grant passed down a nested module is still in a file it checks, and it fails on anything a template could deploy from source it does not read: a registry, template-spec, JSON or out-of-tree module, a `Microsoft.Resources` nested deployment, template spec or deployment stack, an import from outside the checked files, and any Bicep extension outside the sync module. Resource types and property keys are compared without regard to case, as Azure compares them. No evaluated snapshot may hold a Graph or `Microsoft.Resources` resource or an app role assignment. | The app registration's own permissions are set in Entra, not in the templates (section 1, row 1.3). The check can't see a grant made there. |
| 16.3 | I, S | The sync copy serves a route that answers people or returns content: a tool, a REST route, the console, sign-in or the installer. | The function loader registers `health` alone in sync mode, and the other modules aren't loaded. A test loads the real function files through the real loader and checks every route the answering copy registers is absent. The CI boot step runs the built image in sync mode and requires a 404 on the MCP endpoint, sign-in, the console, the installer and REST routes that answer in the answering container. The app has no ingress, so it has no address at all. The host's landing page is off, so `/` gets an empty 204 from the host and runs no function. | None. |
| 16.4 | T, E | A wrong mode starts the answering copy next to A15: a typo in the setting, or `answer` set on the sync app. | An unknown value is refused, not defaulted: the startup check exits before the host starts, and the loader throws as a backstop. The template check requires `MCP_RUN_MODE=sync` on the sync app. If `answer` were set there anyway, the container has no application keys, so the startup check refuses to start it, and it has no address to reach if it did. | An Azure operator can change both the mode and the keys on the sync app. Same position as 16.1. |
| 16.5 | E | Code running in the sync copy, from a compromised dependency or image, uses A15 or A22. | The sync copy loads only the health route and what it imports, takes no requests from outside, and holds no session or session store key: the template check fails if the sync app names `MCP_DATA_ENCRYPTION_KEY` or `MCP_SESSION_HMAC_KEY`, in source or in the evaluated snapshot, or binds any secret but the grant key and the grant client secret. The templates grant A15 nothing. A22 reaches what row 16.6 lists and no more. | Whatever a deployment grants A15 is available to code that runs in the sync copy. With `syncCopy` on, the templates give the sync copy the grant store and its key (A18, section 18), so that code also reads every opted-in person's mail in full, past the window and deny lists, and can't send, write or delete. The copy is no longer the keyless app it was: the grant key and the grant registration's client secret are in its environment. With chosen sites on, it also reads every picked site in full, past the deny list and blocked labels (section 21). The image's supply chain (section 11) is the control. |
| 16.6 | E, I, T | A22 reaches more of storage than the sync copy needs: people's sessions and MSAL cache, the whole account, or other secrets in the vault. | A22's roles are on single tables, never the account, and on the grant key and grant client secret, never the vault: Reader where the copy only reads (chosen sites, `serviceSettings`, the deny lists, per-person service overrides and mail settings), Contributor where it writes (the grant store, stop record, cursors, leases, usage, policy revision, site tripwire, audit, and the sync loop's controls). Nothing on `mcpSessions`, `mcpMsalCache` or `mcpInstallNonces`. `scripts/sync-identity-check.js` holds this on the evaluated snapshots: exactly one role per listed table with the right role, one on each of those two secrets, nothing else for A22, no Azure role for A15, and A22's id in no other resource. In sync mode the server refuses any table not on the list before a request is built, refuses the account-wide table client and sends no `createTable` (`syncTables.ts`, `storageClient.ts`). A test runs a grant's whole life in sync mode and fails if it touches a table off the list or writes a read-only one. | A role can't express append-only: Contributor on `IndexGrantStops` lets code in the sync copy delete stop rows, as A6 can (row 18.5). Read on the deny lists and per-person settings exposes what A7 holds to that code. A22 can edit grant rows, bounded as row 18.9 says. An Azure operator can widen A22's roles outside the templates; same position as 16.1. |

---

## 17. The index change feed

[`src/services/changeFeed/`](../src/services/changeFeed/) reports what changed
in one mail folder or one SharePoint drive, as an index grant's owner, for the
server's own index sync ([index change feed](index-change-feed.md)). It is off
unless `MCP_CHANGE_FEED_ENABLED=true`, and it is not a tool or a route. It adds
two tables (A16, A17), a lease table that holds only grant ids and expiry times, and no outbound destination beyond Graph. It doesn't
create the grant or the sync loop that calls it; those carry their own review.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 17.1 | E | An agent, a browser or a script calls the feed and learns what changed in someone's mail. | No tool and no route. `changeFeedNoSurface.test.ts` follows every import from every function module and fails if one reaches the feed or its cursor store, and checks that the routes and the `tools/list` result are the same with the feed on as off. | Code running inside the server process can call it, as it can call Graph. |
| 17.2 | T, E | A substituted cursor makes the server read somewhere it shouldn't: a URL in place of a handle, another grant's handle, or a handle for another source. | The index holds only random handles; the URL stays server-side. A handle is looked up under its grant's partition and its row's source must equal the call's. All three are refused before any Graph request, and tests cover each. | None known. |
| 17.3 | T, E | A stored or returned delta link points at another host, another folder or drive, another mailbox, or another resource. | Each link is checked before it is followed and before it is stored: `https`, `graph.microsoft.com` exactly, no port, user info or fragment, and the v1.0 delta path of the bound source, with the grant owner's own id as the only `/users/` id accepted. The parsed form is followed, so `..` and encoded separators can't change the target after the check. | None known. |
| 17.4 | T | Someone with write access to storage (A6) edits a cursor row to point a handle at another source, or copies one between grants. | The link is an AES-GCM envelope under the grant key, bound to table, grant, handle, source, owner, parent and link kind; an edited or moved row fails to decrypt and is refused. | A6 can delete rows, which only forces a full walk. |
| 17.5 | I | An id, or the time an item changed, reaches the index for an item the live tools would refuse. | Whole-source rules (service, owner switch, folder deny list, site allow-list, drive in site) are checked on every page and refuse the call. Each changed item is judged by the label gate, and drive files by the deny list on their path, before any id leaves. A refused item is reported only as `removed`, indistinguishable from a deletion. Mail is the owner's own mailbox only. | A deletion of an item the index never held still names its id. Its folder or site already passed the whole-source rules. |
| 17.6 | I | A rule changes and the index keeps content it now refuses, because delta never reports rule changes. | The policy revision rises after every settings write that can narrow access, after a restore, and when the environment's defaults change; every page carries the revision read before its rules. A write that can't raise it logs `ALERT policy revision not raised`. | An edit made directly in storage doesn't raise it. The index's own recheck deadline is what removes content then. |
| 17.7 | S | An old handle is replayed long after the index moved on. | Valid only for its own grant and source, and only until 8 days after its successor is used; then refused and deleted. A grant that has ended can't be opened (section 18), so none of its handles can be used, and the sync copy deletes them the next time it is asked to read for that person. | Within the 8 days a replay re-reads changes the owner may already have read, under every rule in force at replay time. |
| 17.8 | D | Sync uses up the owner's Graph quota, including by two replicas reading one grant at once. | 50 items a page and one page per call. At most two Graph requests in flight per grant across every replica: a limiter on the grant's Graph client gives every page read for the grant in a process the same two slots (`grantLimiter.ts`), and a lease row per grant in `IndexGrantLeases` lets one process read a grant at a time (`grantLease.ts`). A second replica is refused `grant-busy` before any Graph request. Every request checks the lease's confirmed expiry before it is sent, with a 15-second margin, and a held-back request refuses its page rather than count as a refused item. Tested with a second replica's lease, a dead replica's lease, a lease taken over mid-page and a lease that can't be renewed. | The caller sets the pace between calls. The fence assumes replica clocks within 15 seconds of each other and no single Graph request running past that margin; beyond that, two replicas' requests can overlap for that long. |

---

## 18. Index grants

[`src/services/indexGrants/`](../src/services/indexGrants/) lets the sync copy
read an opted-in person's mail while they aren't present ([index
grants](index-grants.md)). Off unless `MCP_INDEX_GRANTS_ENABLED=true`. It adds
A18 to A20, a second registration's token endpoint behind TB3, and no route,
tool or bearer. The console that opts people in is section 19; the sync loop
that opens grants is section 20. With `syncCopy` on the templates give the
sync copy the grant store and key (row 16.6) but not yet the grant
registration's settings, so until a deployment sets those nothing uses a
grant. With it off,
nothing here exists and nothing above changes.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 18.1 | E | An agent, a browser or a script uses a grant to read someone's mail. | A grant has no route, no tool and no bearer. `openGrantForSync` is the one way to use one, and it refuses unless the process runs as the sync copy and holds neither session store key; the function that decrypts a grant's token refuses the same way. `indexGrantsNoSurface.test.ts` follows every import from every function module and fails if one reaches the code that uses a grant, and checks routes and `tools/list` are the same with grants on as off. The grant modules a route reaches are the store, from logout and the console (section 19), to end and create grants, the stop record, and the read-only count of today's operations. | Code running inside the sync copy can open grants. That is row 18.7. |
| 18.2 | E | A grant is used to write, send or delete, or to read files, calendar, contacts, the directory or someone else's mail. | The grant registration (A19) carries delegated `Mail.Read` only, so Entra issues nothing more. Every token response is checked as well: any scope beyond `Mail.Read` and the sign-in scopes refuses it, ends the grant and logs `ALERT grant registration issued more than Mail.Read`. The grant's Graph client sends only GET, and only to the owner's own mail folders, messages and delta links under `/me` or the owner's own `/users/{id}`, on Graph's v1.0 host; everything else, `$batch` included, is refused before it is sent. Tests cover each write method and each other path. The registration can't be the one people sign in through. | The alerts on a change to A19's permissions are deployment rules, outside this server. |
| 18.3 | E | A grant outlives the way it should have ended. | Each ending is tested: opt-out, sign-out everywhere (logout ends the grant before the sessions, and answers 503 leaving the person signed in if it can't), Entra refusing the refresh token (departure, revocation, password reset), the chosen lifetime, a stop the index reports, an opt-in number that doesn't match the index's, 14 days without a successful sync, a widened scope, and a newer opt-in. Every check runs before the token is redeemed, again before every operation, and again before every Graph request the session sends (`grantUse.ts`, on the grant's Graph client), so a grant ended while a session is open stops before its next request, including part way through a paged folder list or a batch read; the operation it cut short is refused whole and the session stays refused. Tested with a stop between folder-list pages and one between batch-read items. A renewal (same grant, newer opt-in number) refuses an open session as `renewed` without ending the renewed grant, and an ending only deletes the row it judged; tested with the renewal between operations, between folder-list pages, before the open and inside the open's refresh. The lifetime is anchored on when the person last chose it and only their own console session moves it; use never does. | An access token already issued lives up to about an hour. A session opened before Entra disabled an account keeps reading until that token is refused, because only this server's own endings are checked between requests. A request already sent when a stop lands (at most the grant's two in flight) is still answered. `always` has no end date by the person's choice. Turning grants off ends every grant when the answering copy next starts (row 19.6). |
| 18.4 | T, E | A compromised index chooses what the sync copy reads: an excluded folder, old mail, another person's mailbox, a stopped person. | Every operation runs with the grant's own bounds, never the index's: Junk Email, Deleted Items and Drafts are refused by name and by the mailbox's own ids for them, before anything is read; mail received before the window (`MCP_INDEX_MAIL_WINDOW_DAYS`, chosen by the deployment) is reported `removed` before its label or body is read; there is no mailbox parameter, and the Graph client accepts only the owner's own. A stopped person is refused by this server's own record (18.5), whatever the index sends. | The index still picks which of the person's allowed folders and messages are read, up to the day's cap (18.6). |
| 18.5 | T | A restore, of the grant table or of the index, brings back a grant that was stopped. | This server keeps its own stop record (A20). Ending a grant writes its stop row first and deletes the grant row second. Each row covers opt-in numbers up to a value, so a grant row restored from before the stop is refused and ended. Rows are only ever created; a test fails on any other write to the table. A pending stop counts at once, and no new opt-in is accepted for that person until the index confirms it. A new opt-in needs a number no stop covers. Stops the index reports are written here at once (`recordIndexStop`), so a stop in either record holds. When the record can't be read, nothing is read. A row the build can't parse covers everything. | Someone with write access to storage (A6) can delete stop rows, which Table Storage doesn't prevent. The index's own record, which only its API can add to, still refuses the target's writes and searches. |
| 18.6 | R, D | The sync copy reads mail without a record, or far more than a sync needs. | Every open and every operation writes an audit row naming the grant and the folder through `logAccessStrict`, before anything is read, and is refused when the row can't be written. Each operation is reserved against a per-person cap for the UTC day (`MCP_INDEX_GRANT_DAILY_OPERATIONS`, 10,000 by default) and refused past it or when the count can't be written. Each person sees their count on their console page (section 19). | Code that controls the sync copy can skip both. The signal that survives that, reads with no matching index writes, needs the index's half and isn't built here. |
| 18.7 | E | Code running in the sync copy reaches people's sessions, or code in the answering copy reaches grants. | Grants are encrypted under their own key, refused if it equals either session store key; the templates compare the keys as the code decodes them, trimmed and in either case, so a case variant of a session key is refused too. The grant functions refuse to run where a session store key is set. The template check fails if the sync app names either key (row 16.5). The code that uses a grant imports nothing of the session store, its MSAL cache or the sign-in registration's client (`indexGrantsNoSurface.test.ts`). The answering copy creates, renews and ends grants and never decrypts one: renewal seals the token from a fresh consent, and a test fails if a decrypt appears in the grant code outside `loadGrantSecret`, which refuses outside the sync copy. With grants off, every grant function that reaches storage or Entra refuses, and the image refuses to start as the sync copy. | What row 16.5 says: code in the sync copy, once it holds the grant store, reads every opted-in person's mail in full and can't send, write or delete. Who may run code there is the row 6.2 set and nobody narrower. Its storage is scoped to single tables and kept off the session tables (row 16.6). |
| 18.8 | S | A grant records the wrong person's consent, or a token this server didn't check. | The consent's ID token, redeemed over TLS with A19's secret and the PKCE verifier, must carry the opting-in person's object id and tenant. `createGrant` and `renewGrant` accept only a consent `redeemGrantConsent` produced in this process, for the same person. Tests cover a consent by someone else and a forged consent object. | The console's flow, its state and its verifier, is row 19.4. |
| 18.9 | T | Someone with write access to storage (A6) edits a grant row to live longer or carry a newer opt-in. | The owner, lifetime, anchor and opt-in number are bound into the token envelope's additional data; an edited row fails authentication and is refused. Tested. | The last-sync time isn't bound, so A6 could postpone the 14-day stop. A6 can already delete stop rows (18.5). |

## 19. The search index console

[`src/services/indexConsole/`](../src/services/indexConsole/) is where people
opt their mailbox into the retrieval index and out again, administrators pick
shared sites, and anyone entitled clears a target ([search index
console](index-console.md)). On when `MCP_INDEX_GRANTS_ENABLED=true`. It adds
A23, seventeen routes behind the console session (TB2), three of them for the
webhook's credentials (section 22), and calls from the
answering copy to the index (`status`, `opt_in`, `stop`, `clear`,
`clear_status`) over the transport `find` uses. With it off, every route answers
404 and nothing is read or written, which `indexConsole.test.ts` and
`indexGrantsNoSurface.test.ts` hold.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 19.1 | E | An agent, or a script holding an installed client's session, opts someone in, clears the index or flips a switch. | The routes take only `authenticateConsoleRequest`: the `mcp_session` cookie with a console cookie bound to it, the Origin check, and a browser session (row 7.3). No tool reaches any of it. A person reaches only their own mailbox; picking sites, clearing anyone else, the firm, and both switches need Global Administrator (`authorizeAdmin`, audited on refusal). | A Global Administrator's browser session is a single point, as for every admin route. |
| 19.2 | T, E | An opt-in gets past a stop the person never saw, or a late clear undoes a newer opt-in. | The index judges every opt-in against the record number its screen read when the person was shown it (`status`), and that number is never read again: not after they agree, and never from anywhere else. A screen refused for good is never sent again, by the person or by anything here; the person sees a new screen, which reads the number again. While a clear covering the target waits for the index, no opt-in for it is sent. Tested: an opt-in that loses to the index's own stop, and one held behind a person's own waiting stop. | Someone with write access to storage (A6) could raise a waiting screen's number. The index still refuses any opt-in older than a stop covering the target, so that gets past only stops added between the screen and the agreement. |
| 19.3 | T, D | A clear is lost, or the console calls it done before the index has recorded it, and the target keeps being searched or synced. | A hold on the target goes into this server's stop record (A20) first. The sync copy reads nothing the hold covers, before every open and every operation, until the index has recorded the clear: a mailbox is refused with `held` and keeps its grant, and a chosen site, the label proof's included, is refused with `held` and keeps its chosen row. A firm-wide hold, or a hold row this build can't read, covers every mailbox and every site. The request is written next, before anything is ended or sent, so a stop that fails part way is finished by the next try. A stop then ends the grants it covers in A20 and removes the sites it covers, still before anything is sent. The request counts only once the index answers with the entry's number; until then the console says "not cleared yet", the sync copy's reads of it are held, search leaves the target out, and no opt-in for it is sent. A clear-status answer counts only for the clear and request it names. An accepted clear is asked about again each time the console lists it, until its count is zero. It is sent again every minute with the same request id and alerts the operator once after five tries. When the requests can't be read, every mailbox counts as held, and when the holds can't be read, no site is read. Tested with an index that can't write its record, one that can't be reached, a restart, storage that refuses the request, a stop whose grant can't be ended at first, zero sync reads of a mailbox and zero Graph reads of a site while a rebuild of it or of the firm waits, an unreadable hold, and a crossed clear-status answer. | A restore of this server can lose a waiting request; the person was told it hadn't happened, and the alert names the request so it can be repeated. |
| 19.4 | S | Someone completes another person's opt-in, or plants a consent on their screen. | The consent redirect comes from another site and decides nothing: it puts the code and screen id in the URL fragment, which no server receives, and the console posts them under the person's own console session. The screen must have been shown to that person. The code is redeemed with the screen's PKCE verifier, sealed under the data key and bound to the screen, and the ID token must carry the person's object id and tenant (row 18.8). Screens last 30 minutes. | The fragment holds a single-use code in the browser's address bar until the console reads it and clears it. |
| 19.5 | I | The console tells an administrator how much mail someone has, or one person about another's mailbox. | An administrator sees mailboxes by age and last error only; coverage and first-pass state go only to the mailbox's owner, as the index itself answers (`status` as an administrator carries none for a mailbox). A person's page asks the index as that person and shows only their own mailbox. Clears are shown to a person only for their own mailbox. | |
| 19.6 | E, D | A compromise of the sync copy or the index can't be contained without ending everyone's choice, or nothing ends every grant. | Suspend: append-only rows in A20 that the sync copy reads before every open and every operation, of a grant and of a chosen site alike, and before a site sync cycle starts, so the tripwire and the label proof read nothing either; suspended refuses and keeps the grant or the chosen row, and a row it can't read counts as suspended. Tested: zero Graph reads of a site, an open session's included, and of the proof site while suspended or while the newest switch row can't be read, and reads again after Resume without the site being chosen again. End all: a whole-firm clear and stop, which ends every grant here and removes every site before it is sent. Both are in the admin console and the [incident response](incident-response.md#the-search-index) steps, beside disabling the grant registration and removing the sync identity's site grants. | Turning the feature off keeps the sync copy from starting and ends every grant and chosen site here, each grant with an `ended` row, when the answering copy next starts, retrying every minute and alerting while it can't; turning it back on brings none back. The index isn't told, so end all is still the step that empties it. A site granted to the sync identity stays granted at the site until removed there. |
| 19.7 | S | A wrong answer from the index is believed: another request's clear, a done clear that isn't, an opt-in number from nowhere. | Every answer is checked field by field against the protocol major; one that doesn't fit, names another request id, or carries no entry number is treated as the index being unavailable, which leaves a clear waiting and an opt-in unrecorded. A clear is done only when the index says so and its count is zero. | A compromised index can claim a clear it never made. Search and sync through it then depend on the index's own refusal; this server's stop record still holds for a stop. |

---

## 20. The index sync loop

[`src/services/indexSync/`](../src/services/indexSync/) asks an outside index's
writer what is due and sends it opted-in people's mail as clean chunks, read
through their grants ([index sync loop](index-sync.md)). It runs only in the
sync copy, and only with `MCP_INDEX_SYNC_LOOP_ENABLED=true`; with it off
nothing here runs. It adds A24, one outbound destination, the index writer,
behind a private address, and no route, tool or inbound path. With
`MCP_SITE_INDEX_ENABLED` on as well, it also reads the chosen shared sites
with the site identity (A15), only through the sync cycle of section 21
(row 20.10).

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 20.1 | E | An agent, a browser or a script reaches the loop, or the copy that answers people runs it. | No route and no tool. `indexSyncSurface.test.ts` follows every import from every function and MCP module and fails if one reaches the loop or the folder list, and checks the loader loads the loop in the sync copy alone; the answering copy never loads its code. The sync copy has no address (row 16.3). | None known. |
| 20.2 | I, S | The loop sends people's mail, or its identity's token, to the wrong host: a mistyped setting, a hijacked name, a DNS answer that changed. | The writer URL must be `https` with no user info, query or fragment. The image refuses to start when its host is a public address, or a name with any public or no answer. Every connection resolves the name again and refuses to connect on any public answer, so a changed answer is caught at the next connection, not the next restart. Loopback and link-local, the metadata endpoint included, count as public. No redirect is followed. Tests cover each range, each mapped form, a changed answer and the startup refusals. | A host inside the firm's private ranges that isn't the index would pass; the network rules that let the sync copy reach the index's subnet and nothing else private are deployment rules. TLS still has to verify the writer's certificate for the name. |
| 20.3 | T, E | A compromised or buggy index steers what is read: a stopped person, another person, an excluded or denied folder, old mail, a forged cursor. | The index only names a partition, an opt-in number, cursor handles and items to check. Opening the grant checks this server's own stop record and the number before the token is redeemed (row 18.4), and every operation checks them again, so a person stopped on this server, or one whose numbers disagree, is never read; the session must be the named person's. The folder list is built here, after policy, and items to check in a folder off it are answered removed unread. A cursor must be a handle the change feed issued for that grant and that folder (row 17.2). Every answer is checked field by field and anything that doesn't fit is the index being unavailable. Tests cover each. | The index still chooses which allowed folders and items are read, and when, within the caps (20.4). A stop the index makes on its own is heard only on the next call, so it can cost the read already in flight: the folder list when it lands before the source list, the current page mid-walk, never a read after the refusal (docs/index-sync.md, "What a stop guarantees"). |
| 20.4 | D | A misbehaving index makes the loop read everything again and again, or the loop crowds out people's own Graph use. | Each folder may be walked from the start once an hour and three times in 24 hours; a fourth holds it until an operator deletes its row, and logs `ALERT index full resync held`. A walk is counted before it starts and never starts uncounted. The grant's daily operation cap still applies (row 18.6). At most two Graph requests per mailbox are in flight across workers and replicas: the excluded-folder lookups that open a grant, the folder list, batch read, batch check and the presence check's listing take the grant's lease and shared slots, as the change feed does (row 17.8), and opening counts as one operation against the daily cap. A folder list with an unusable or repeated next link, or more pages than it can need, is refused whole rather than followed or cut short, and each page is requested only after the loop's step check, so a hold, stop or switch ends it before its next page. The loop runs in the sync copy, a separate app. A busy, unavailable or missing answer on any call to the index, or a wait it names, makes the loop back off before its next call, never sooner than the named wait and never longer than 15 minutes, so the loop doesn't press a struggling index (API4:2023); tests cover `due`, `sources`, `write`, `check_results` and `presence`. The weekly presence check reads at most 25 folder listings of ids and one batch read per folder that has candidates, and stops at 20 items. | Within the caps the index sets the pace. A cap row is in A24, which A6 can delete. The sync copy writes the cap table, so a sync copy that itself misbehaved could clear its own counts: the cap guards against the index, and the switch (20.6) is the control over the copy. |
| 20.5 | T | Two copies, or two workers, sync one partition at once and interleave cursors or a walk's deletions. | The index holds a partition for one caller and refuses a message under any lease but its newest, or after the hold. The loop stops starting reads and writes a minute before the hold ends by its own clock, and drops the work on `lease_lost` or `epoch_changed`. The grant's lease keeps two readers off one mailbox even if holds overlapped. Tests run two copies with two workers each over six mailboxes and fail if any mailbox is worked twice at once, and stall a copy past its hold while another syncs the partition, then check the first reads and writes nothing more. | The loop's deadline assumes its clock and the index's agree to within the minute's margin. |
| 20.6 | E, T | The loop can't be stopped quickly when something is wrong, or the workload being stopped clears its own stop. | One row in `IndexSyncControl` stops it for the whole firm; every step reads it first, so it stops at the next step. A row that can't be read, or a missing table, counts as stopped. The switch has the table to itself and the sync copy's storage identity holds only Reader on it, so the copy it stops can't delete or overwrite it; the counts the copy writes are in a separate table (A24). In sync mode the code also refuses a write to any table the copy only reads before the request is built. `sync-identity-check.js` holds the role to Reader in the evaluated templates, and tests check the copy never writes the switch and every write to it is refused. The table isn't in the settings snapshots, so a settings restore can't turn the loop back on. The loop setting is also read on every step. | The switch stops reading and ends no grant; disabling the grant registration does that. Someone with A6 can delete the row; same position as row 18.5. |
| 20.7 | I | A page goes to the index with an item missing, so a walk from the start deletes it, or the cursor moves past something never sent. | A page with any changed item the batch read gave no verdict on isn't sent, so its cursor stays. A page larger than one write goes as a chain on one cursor, and only its last write can end a walk. A source list is the same risk for whole folders, since a folder left off it reads as gone: a Graph folder page or row without the shape Graph documents refuses the list, and none is sent (API10:2023); so does a next link that is present but null, that leads to any listing but the one being paged (another folder's children, a folder, another person), or that carries no forward paging position (no `$skip` or `$skiptoken`, one that repeats, or a `$skip` other than exactly the folders already read, so neither an overlap nor a gap passes), since its rows would be read as the rest of this listing or its gap left out; one validator judges every link, and tests cover each shape. | A message that never gets a verdict holds its folder's cursor; the folder goes stale and shows as stale on the index's side. |
| 20.8 | I | The tag list reaches the index for a person who can't open its entries. | The grant can't open the list, so the sync copy can't tell which entries a person may open; a mailbox write carries the whole list as the sync copy reads it, and the index stores only entry numbers, so a question can filter only by entries the asker can open. Nobody's sign-in gets a wider permission. A site write carries no entries. The list's names never leave in a list update, only keyed digests (section 15). A list read in part is never sent. | Accepted: the index's database records that a person's mail mentions a name whose entry they can't open, which an administrator of that database could read. |
| 20.9 | I, R | The weekly presence check sends an item policy refuses, or content, or reports well on a pick it couldn't make. | The pick lists ids and times only, of mail received inside the grant's window (`MCP_INDEX_MAIL_WINDOW_DAYS`: the query carries the bound and any row Graph returns outside it is dropped, so nothing is read about older mail), in folders on the source list, through the grant (an operation, an audit row, the lease and its slots, never an excluded folder), and every candidate goes through the batch read, so the same policy as the walk applies. `presence` carries ids by folder, never content. A listing or read that failed, or an item with no verdict, sends no check at all, so the index keeps the check due and its signal alerts after 8 days rather than reading a short pick as healthy. The answer must name only items asked, in the order asked, or it is the index being unavailable. Tests cover each. | The pick looks in at most 25 folders, so mail only in later folders is never asked about. |
| 20.10 | T, E | A compromised or buggy index steers the site identity: a site that isn't chosen, one chosen under another number, a drive that isn't the site's, or a read outside a sync cycle. | The index only names a site, an opt-in number, cursor handles and items. A site is opened only through `startSiteCycle`'s cycle (row 21.1), and only while its chosen row is live under the number the index named; the cycle then checks the chosen row under that same number, the allow-list, the grant, the tripwire record and the cycle's age before every operation, so a renewal part way through a work refuses its next read (tested), and refuses a drive that isn't the site's own. The source list is the site's drives as Graph lists them, and items to check under another kind of source or another drive are answered removed unread. A work takes a cycle only when it lasts past the work's deadline, and a refusal about the cycle ends it for every worker. Tests run a site's work through the real cycle in sync mode and check it touches only the sync copy's tables. | As row 20.3: within the chosen sites the index chooses what is read and when. `target_stopped` for a site records nothing here, since the sync copy can't write the chosen list; the console's clear and stop does that. |

---

## 21. Chosen sites

[`src/services/siteIndex/`](../src/services/siteIndex/) lets the sync copy read
shared sites an administrator picks with its own managed identity (A15) and
Graph's `Sites.Selected` ([chosen sites](index-sites.md)). Off unless
`MCP_SITE_INDEX_ENABLED=true`. It is the deployment's one application
permission. It adds A21, the tripwire record, Graph calls as A15 behind TB4,
and Azure Resource Manager reads of two alert rules. It adds no route: sites are
picked in the search index console (section 19), whose chosen list (A23) the
sync copy reads and never writes. The administrator grants A15 its role and sites outside the
templates, with `scripts/site-identity.js`. With it off, nothing here exists,
the routes, tools and templates are unchanged, and nothing above changes.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 21.1 | E | An agent, a browser or a script uses the site identity. | No route, tool or bearer uses it. `startSiteCycle` is the one way in and refuses unless the process is the sync copy and holds neither session store key. `siteIndexNoSurface.test.ts` follows every import from every function module and fails if one reaches anything in `services/siteIndex`. Routes and `tools/list` are the same with the feature on as off. A15 is never on the answering app (16.1). | Code running in the sync copy can use it: row 21.6. |
| 21.2 | E | A15 reads past the picked site: another site, another drive, mail, OneDrive, the directory or search, or writes. | The sync copy's Graph client builds only reads of the picked site and its own drives, as Graph lists them to A15, and Graph's delta links for those drives on the v1.0 host. Every write method throws before anything is sent; the one POST allowed is `extractSensitivityLabels` on a file, with no body. `$batch`, `..`, other hosts and `beta` are refused. Tests cover each path and method. Graph's own half is `Sites.Selected`, which opens no site that isn't granted. | The client is this server's half; code in the sync copy bypasses it, and then the grants at Graph are the limit (21.3). |
| 21.3 | E | A15 is granted more than the picked sites: another site, a tenant-wide app role such as `Mail.Read` or `Files.Read.All`, or mail through Exchange RBAC for Applications. | Before every sync cycle, which lasts at most an hour, the sync copy tries a set-aside site, mailbox and OneDrive, never granted. Only 403 passes: a success trips it, and a 404, throttle or failure stops the cycle. A trip stops every read in the process at once, is recorded in A21 so a restart keeps it, and logs an alert; only an administrator clears it. Each pass logs a line whose absence is the liveness alert. No cycle runs unless two different Log Analytics rules, one whose queries read only Entra's audit log (`AuditLogs`) and one whose queries read only Exchange's admin log (`OfficeActivity`), exist, are enabled, name A15's object id and the grant registration, and have fired in the last 30 days; A15 reads them through Resource Manager with Monitoring Reader. The administrator's audit lists A15's app roles, delegated grants, every site's grants and its Exchange service principal and role assignments, and compares them with the chosen list. Nothing in A15's token is relied on. | One extra site, or mail access scoped to leave the set-aside mailbox out, gets past the tripwire; the alerts and the audit catch those, not this server. The gate reads each rule's configuration and Resource Manager's record that it fired; that a rule's query matches every form of grant is shown by the monthly test event, not by the server. A Purview alert policy can't be read by the sync copy, so only Log Analytics rules pass the gate. None of this has run against a live tenant. |
| 21.4 | T, E | A compromised index chooses what A15 reads: a site that wasn't picked, a picked site past its lifetime or off the allow-list, or a drive in another site. | Opening a site requires it to be on the chosen list within its lifetime, on the allow-list and granted. A drive must be one Graph lists for that site. All are checked again before every change feed page, batch read and batch check, from this server's records and never from what the index sent. Tests cover each. | The index still picks which of the picked site's files are read. |
| 21.5 | I | Labelled content reaches the index because label support is off, or a label answers empty. | While any label is blocked, each cycle first reads a known label back from a Word file and a PDF in a picked site, each stored at least a day after the label was published; an empty or wrong answer refuses every site. A cycle that started with no label blocked reads the policy again before opening a site and before every operation, and refuses once a label is blocked, until a new cycle proves support; each operation's own label gate judges by that same read. The batch read also judges the label inside each file and refuses on either (section 14). | The proof shows the switch is on for one label. A file whose own label can't be read is handled as section 14 says. |
| 21.6 | E | Code running in the sync copy, or a token taken from A15's identity endpoint, reads the picked sites. | The sync copy holds no person's session (16.5). A15 holds the read role only, so neither can write. Containment is at the sites: `remove-all` removes every grant, and the [incident response](incident-response.md#chosen-sites) steps say so. | Code in the sync copy reads every picked site in full, past the deny list and blocked labels. A stolen token reads them for up to 24 hours from anywhere and can't be revoked, and Conditional Access doesn't apply to managed identities. Accepted for this release, resting on 21.3. Who may run code there is the row 6.2 set. |
| 21.7 | R | A15 reads a site without a record. | Opening a site, every operation, and each read of the label proof's site and files write an audit row naming the site (and drive and file where there is one) through `logAccessStrict` before Graph is called, and are refused when it can't be written. | Code in the sync copy can skip it. A per-site daily cap and the index-side count of reads without writes aren't built here. |
| 21.8 | T | Someone with write access to storage (A6) adds a chosen-site row, or deletes the trip row. | A chosen-site row is A23's, written by the console. Its key is its site id in base64url, and a row whose key isn't its own site id's, edited to name another site or moved under another key, chooses nothing in the console or the sync copy, so a per-site clear, which deletes the row under the site's key, can't leave a readable row behind. A row in any other shape chooses nothing. A chosen row reads nothing unless the site is also granted at Graph, which A6 can't do, and the audit compares the two. Tests cover each. | Deleting the trip row lets sync start again after a trip, once the process restarts. The trip's alert has already fired by then. |
| 21.9 | D | A trip, a broken alert rule or a failed proof stops sync. | Intended: every one of them fails closed. The index's own freshness checks see sync stop. | A set-aside item deleted by mistake stops sync until it is replaced. |

---

## 22. The index changes webhook

[`src/services/indexChanges/`](../src/services/indexChanges/) lets another
system the firm runs ask this server to check, rebuild or stop what the index
holds for a mailbox or site, when it finishes a change this server can't see
([index changes webhook](index-changes.md)). On when
`MCP_INDEX_GRANTS_ENABLED=true` and `MCP_INDEX_CHANGES_ENABLED=true`. It adds
A25, TB9, two routes (`POST /api/index/changes`, `GET
/api/index/changes/{changeId}`), three credential routes behind the console
session (section 19), and one call from the sync copy to the index writer,
`check_now`. With it off, all five routes answer 404 and nothing is written
for it, and the sync copy, which reads the setting itself, reads no ask and
sends no `check_now`, even for asks kept while it was on; `indexChanges.test.ts`
and `indexConsole.test.ts` hold both.

| # | STRIDE | Threat | Current mitigation | Gap |
|---|---|---|---|---|
| 22.1 | S | Someone calls the webhook as one of the firm's systems. | Each request proves a live credential. An Entra token must be signed by a key the tenant publishes (RS256 only), carry this tenant as issuer and `tid`, one of this server's audiences, an unexpired lifetime of at most 24 hours, no `scp`, and `oid` equal to `sub`; the `oid` must be one live credential's. An identity holds at most one live credential, by a reservation row written in the same transaction as the credential, so concurrent issues can't leave two that refuse each other as ambiguous; a test issues twice at the same moment, fresh and over a revoked credential, and another finds two live rows from before reservations and refuses a third issue without writing. Once an identity has a reservation only the credential it names authenticates, and only while it is live, so a row with no reservation can neither make the identity ambiguous nor take it over, and revoking the holder refuses the identity rather than promoting another row; a test lands such a row after a new issue's check and revokes the holder. A revision from before reservations writes without one, so issuing Entra credentials stays off until the operator turns on `MCP_INDEX_CHANGES_ENTRA_ISSUE` after confirming no such revision runs ([staged](index-changes.md#turning-on-entra-credentials)); a test finds an issue refused with it off, writing nothing. A signed request carries an HMAC-SHA256 over the method, path, timestamp, nonce and body digest, compared in constant time, under a secret derived from the session HMAC key and a per-credential salt, so no secret is stored. A revoked credential is refused; an expired secret is refused, and says so only to a request whose signature matched. Tests cover a delegated token, another audience, tenant, issuer, identity, key and an expired token, and a wrong signature, path, unknown and revoked credential. | A secret is a bearer value until it expires or is revoked; the admin console shows it once and the system keeps it. A compromised workload's identity can call as itself. Rotating `MCP_SESSION_HMAC_KEY` invalidates every secret at once. |
| 22.2 | E | A credential reaches beyond what it was issued for: search, read, opt someone in, another mailbox or site, or the whole firm. | Only the two webhook routes take these credentials, and they take nothing else; no tool, MCP path or console route accepts one. The webhook can only check, rebuild or stop. Every target must be inside the credential's limits, and the action one it may ask, or the whole call is refused before anything is written. A site is always named; the firm can't be named in a call or a credential. A system sees only its own calls. Tested. | A credential issued for any person's mailbox can stop anyone's grant, which is what an offboarding script needs. Issue `stop` only to the system that needs it. |
| 22.3 | T, R | A captured request is replayed, or a retry does the work twice. | A signed request's timestamp must be within five minutes, and its nonce is taken once per credential (`409 replayed`). The request id is the call: the same id from the same system does the work once and answers its state now, and a different body under it is refused. Each target's clear is noted on the call's row before it is kept, so a retry finds it. Every call that proves its credential, accepted or refused, is audited with the system; one that proves none is not (row 8.2). Tested. | An Entra bearer token can be replayed within its lifetime; the request id and the credential's limits bound what that does. |
| 22.4 | D | A stolen or runaway credential forces rebuilds without end, or floods the webhook. | Webhook rebuilds of a partition are capped at one an hour and three in 24 hours, counted here before anything is sent; calls inside the hour join one later slot; a fourth is refused until an administrator's console rebuild releases it, and alerts. Accepted calls per system per hour above `MCP_INDEX_CHANGES_ALERT_PER_HOUR` alert. Bodies are at most 256 KB and 200 targets. Both routes share the `index-changes` per-address limiter (60 a minute by default), checked before the body is read or a signature checked, so someone with no credential can't make the server do unbounded work; a refusal before a credential is proved writes nothing. Concurrent calls that find Entra's key set stale share one fetch, so a burst of bearer tokens costs Entra one request per replica. Tested, with a concurrent cold-cache burst. | The limiter counts per replica, so N replicas let one address make up to N times the limit (as for sign-in). Stops are not rationed, by design: a stolen `stop` credential can end the grants it names, and the people must opt in again. A held partition stays held until an administrator acts. |
| 22.5 | T, D | A clear is reported before the index has it, or a joined rebuild runs on a target meanwhile read. | Rebuild and stop go through the console's clear path (row 19.3): hold, kept request, then the call. The call answers success only once the index has written every entry; otherwise `503`, with the request waiting, held and retried every minute. A rebuild joined to a later slot holds the target from the moment it is kept. Tested with an index that can't be reached and a request that can't be kept. | As row 19.3. |
| 22.6 | I | The webhook tells a system how much someone has indexed, or tells it about targets it can't name. | A lookup answers only the calling system's own call, and only for the targets it named, within its limits. Every lookup, answered or refused (`unavailable` included), is audited with the system that made it once its signature or token is proved and its timestamp is current, refusals inside authentication included (expired, replayed, a nonce that couldn't be kept), so probing for other calls shows. Tested. | The counts before and after a clear of a mailbox say roughly how much of that person's mail was indexed. The index's design returns them with the call's id; a credential limited to the mailboxes it must act on limits who learns them. |
| 22.7 | E, T | The copy that answers people steers the index's checking, or a check removes something no live read refused. | The answering copy can't call the index writer; it keeps asks in `IndexCheckAsks`, and the sync copy sends them as `check_now`, only for a partition it holds a live grant for. `check_now` marks items to check and hides, removes and turns on nothing: an item still leaves only as a `removed` check result after a live read, under a work's lease. The sync copy can't create the table and holds Contributor on it alone. An ask the sync copy doesn't send alerts after 15 minutes. | Someone with A6 can add ask rows, which make the index check items sooner, or delete them, which makes the check wait for its turn. Neither reveals or hides anything. The two copies read `MCP_INDEX_CHANGES_ENABLED` separately: off on the answering copy alone stops new asks, and asks already kept are sent until it is off on the sync copy too ([settings](index-changes.md#settings)). |

---

## Proposals reviewed, not built

Designs that would change this model if built. Their rows join the tables above
in the pull request that builds them, not before.

| Proposal | Review | What a build adds here |
|---|---|---|
| Index grants: a second copy of this server, with no tools, sign-in or public address, fills a retrieval index from opted-in mail through grants on a separate app registration with delegated `Mail.Read` only, and from chosen shared sites through its own managed identity with `Sites.Selected` | [Threat review: index grants](index-grants-threat-review.md). Result: not a pass, with changes needed first. | The mail grants themselves are built: section 18, assets A18 to A20, and the session-key half of row 16.5. The sync copy's storage scoped to its tables is built (A22, row 16.6), and so are the switches that suspend the sync copy and end every grant (section 19). Site grants on the sync copy's managed identity, the tripwire and the check that the Entra and Exchange permission alerts are live are built too: section 21 and A21. So is the sync loop, which reads chosen sites through the site entry points: section 20, row 20.10. Still to come: rows in 6.2 (who can run code as the sync copy, and which identity holds the Graph app role or any Exchange RBAC for Applications assignment). The proposal stays listed here until those land. |

---

## Gap register

Gaps found by this review. Each has a tracker item that links back to its row
above. Items the project already tracked before this review are marked "tracked
separately" in the tables and are not repeated here.

| Row | Gap | Tracker |
|---|---|---|
| 3.8 | Conditional Access is evaluated at the key owner's sign-in and not when an agent key is used, so a key copied to a non-compliant device keeps working until revoked or expired. | Tracked separately |
| 12.1 | The text extraction child runs as the server's user, so code that escapes V8 inside it could read the server's environment and memory through `/proc`; and Node 22's permission model does not restrict its network. | Tracked separately |

When a gap closes, change its row in the relevant table to describe the new
mitigation and delete it from this register in the same pull request.

---

## Penetration test scope

What a test of a non-production instance should cover first, in order. Each
line names the rows it exercises.

1. **Session acquisition without the user's intent.** The install handoff end
   to end, including links the tester did not start from an installer (4.1,
   9.6). Login CSRF and state handling (1.1). Guest and foreign-tenant sign-in
   (5.1, 5.2).
2. **Session lifetime and revocation.** Reuse after logout, after row deletion,
   after Entra revocation, and after key rotation, against more than one replica
   (3.2, 3.3). Idle and absolute limits with a stolen token.
3. **Authorization on every route.** Each `/api/manage/*` route as a non-admin,
   each REST tool route against the deny list, read-only mode and the site
   allow-list, and the same checks through `/api/mcp` (7.1, 7.2, 9.x). The
   session token from an MCP client presented to the admin API (7.3).
4. **Input handling.** Fuzz every opaque-ID parameter, `q` / KQL, `path`,
   `$filter`-bearing arguments and HTML bodies (9.7). Admin SPA XSS (7.4).
5. **Prompt-driven abuse.** Seed mail, documents and invites with instructions
   and measure what leaves the tenant with draft enforcement on, with calendar
   and Teams enabled (9.1, 9.2), and through delegated mailboxes (9.5).
6. **Client code.** Extension update handling against a hostile instance
   response, installer temp files and config permissions (4.2, 4.3), shim path
   containment including symlinks and Windows path forms (4.4).
7. **Storage with write access.** If the engagement includes a storage-scoped
   credential: envelope swap with and without `MCP_ENVELOPE_REQUIRE_AAD`, and
   session-row identity column edits with and without
   `MCP_SESSION_REQUIRE_IDENTITY_BINDING` (2.2, 2.3).
8. **Availability.** Unknown-token request cost, batch size, device-flow
   start-up cost, request body cap, and whether the edge limit can be walked
   around through the Container Apps hostname, including from a Front Door
   profile other than the deployment's own (10.1, 10.2, 10.5, 1.4).
9. **Text extraction.** `format: "text"` on Word, PowerPoint, Excel and PDF
   files built to hurt a parser: zip and PDF decompression bombs, lying zip
   headers, DTDs and external entities, external relationships and PDF actions
   pointing at a listener, malformed structure, and files that make pdf.js
   slow. Check that a blocked label still refuses, that the replica stays up
   and other users' calls are served, and whether anything inside the child
   can reach the server's environment, files or network (12.1 to 12.8).
10. **Index batch read and check.** With `INDEX_SYNC_ENABLED` on, confirm
    that nothing reachable from outside runs them: no route, no tool, and no
    change to `tools/list` (14.1). If a sync loop is deployed, check that a
    deny entry, a blocked label and a site removed from the allow-list each
    turn into a removal, and that a storage outage doesn't (14.2 to 14.4).
11. **Search by meaning with two people.** With `SEARCH_BY_MEANING_ENABLED`
    on and an index filled, run `scripts/access-check.js` with two people whose
    access differs ([the access test](search-by-meaning-access-test.md)), then
    look for differences it can't see: response time and the audit log's
    refusal rows (15.1 to 15.3). The script refuses any URL but `https://`
    before it sends either key (15.10).
12. **The index changes webhook.** With `MCP_INDEX_CHANGES_ENABLED` on and two
    credentials issued, try each refusal: a replayed and a re-timed signed
    request, a token for another audience or a delegated one, a target outside
    one credential's limits, the firm, the other credential's call id, and a
    fourth rebuild in a day. Check that a stop answers success only once the
    index has the entry, and that no other route accepts either credential
    (22.1 to 22.5).

Out of scope: Microsoft Graph and Entra ID themselves, and any instance the
tester's client does not own (see [SECURITY.md](../SECURITY.md)).

---

## Keeping this document current

Update this document in the same pull request as any change that adds an
endpoint, a table, a stored credential, a tool that sends anything outside the
tenant, a new way to authenticate, or a new parser of tenant content, and
whenever a gap above closes. Move the
baseline commit forward when the whole document is re-reviewed, not on every
edit.
