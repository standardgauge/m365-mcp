# M365 MCP Server

Scoped, governed access to Microsoft 365 for Claude and other AI agents, running in your own tenant. An [MCP](https://modelcontextprotocol.io) server for Outlook Mail, Calendar, SharePoint, OneDrive, Contacts, OneNote, Teams and Planner, through the Microsoft Graph API.

A CTO at a hedge fund wanted Claude working in the firm's mail and files. The Microsoft-built connector didn't meet the firm's GRC needs, so we wrote an MCP server that would, and made its controls configurable, so that as regulation of AI agents takes shape each firm can tailor them to what its regulators and its compliance team require. It started in alternative investments. It is built for any firm whose compliance team has to sign off before an agent touches the mailbox, whether that firm answers to the SEC and FINRA or to HIPAA.

Microsoft's own Claude connector honors the user's permissions, but it can't tell the user from the user's agent.

### The controls

- **Agent keys, never wider than the owner.** A user mints a key for an app or agent that reaches the server as them with less than they have: fewer services, some of them read-only, fewer SharePoint sites, extra folder and calendar blocks. A key is not a new identity, and an administrator can narrow or switch off every key at once.
- **Draft mode an agent can't lift.** Mail an agent writes lands in Drafts for a person to send. The agent can tighten the mode but never loosen it, which blocks the two-call send an injected prompt would otherwise need, one call to switch to send mode and one to send. An administrator can enforce draft mode for the tenant or for one user, and then only the admin console lifts it.
- **Outbound policy that fails closed.** Calendar invitations, comments on meeting responses and Teams messages have no draft state in Graph, so each can be set to allow, internal only or block. If the policy, the tenant's domain list or the recipient list can't be read, the call is refused.
- **Two-tier deny lists.** An administrator blocks folders, paths, calendars, notebooks and plans for everyone, and each user can hide their own on top. The same check runs on the MCP endpoint and on the REST routes, and on search results.
- **Per-service read-only.** A service stays readable while its write tools are refused and hidden from the agent's tool list, so an agent can read a calendar for context without being able to move a meeting.

Every allowed and denied call, every sign-in and every policy change is written to an audit log in your own Azure subscription. For compliance and risk reviewers there is a one-page summary, mapped against the HIPAA Security Rule and SEC and FINRA themes, with the gaps marked: [what an agent can never do](docs/what-an-agent-can-never-do.md).

### One instance per tenant

Each deployment is its own Container App, Entra app registration, keys and storage, inside the Azure subscription and tenant it serves. Nothing routes through a third party, Standard Gauge included. Every Graph call uses the signed-in user's own delegated token, with no service account and no application permission, so the server can only reach what that user could reach themselves. A deployment that turns on [index grants](docs/index-grants.md) also reads the mail of people who opt in while they're away, as them, through a separate registration that holds delegated `Mail.Read` and nothing else. A deployment that turns on [chosen sites](docs/index-sites.md) gives that copy one application permission, Graph's `Sites.Selected`, on a managed identity of its own that opens only the shared sites an administrator picked, and never on the app people use.

An internal CTO runs one instance for their firm. An MSP or fractional CTO runs one per client. Either way the deployment tracks this repository's `main` rather than diverging from it, and everything tenant-specific lives in deployment configuration, not in code (see [`AGENTS.md`](AGENTS.md)). A fix made for one firm reaches every firm on its next sync.

### Maintainer

Maintained by [Standard Gauge](https://standardgauge.ai). Firms that want help deploying or governing it can reach us there. Issues and pull requests are welcome here either way; see [CONTRIBUTING.md](CONTRIBUTING.md).

Built on Azure Functions v4 (TypeScript, Node 22), deployed as an Azure Container App, with a React admin UI for managing access controls.

**License:** AGPL-3.0. See [License](#license).

---

## Contents

- [How it works](#how-it-works)
- [Access controls](#access-controls)
- [Deploying your own instance](#deploying-your-own-instance)
- [Entra ID app registration and permissions](#entra-id-app-registration-and-permissions)
- [Configuration reference](#configuration-reference)
- [Connecting a client](#connecting-a-client)
- [Tool reference](#tool-reference)
- [Local development](#local-development)
- [License](#license)

---

## How it works

The server is a single HTTP service. Clients speak MCP to it over JSON-RPC at `/api/mcp`; there is no local bridge process to install and no code running on the user's machine beyond a thin stdio-to-HTTP shim.

```
MCP client (Claude Desktop, Claude Code, any MCP client)
      │  JSON-RPC over Streamable HTTP, with a session token
      ▼
Azure Container App
├── /api/mcp                → MCP protocol endpoint (tools/list, tools/call)
├── /api/auth/login         → MSAL OAuth sign-in
├── /api/auth/callback      → OAuth redirect target
├── /api/mail/*             → Mail and Exchange
├── /api/calendar/*         → Calendar and scheduling
├── /api/sharepoint/*       → SharePoint
├── /api/onedrive/*         → OneDrive
├── /api/contacts/*         → Contacts
├── /api/onenote/*          → OneNote
└── /admin                  → React admin UI
      │
      ▼
Azure Table Storage
├── mcpSessions             → Persistent user sessions
├── mcpMsalCache            → MSAL token cache, including refresh tokens
├── GlobalDenyList          → Administrator-managed deny list
├── UserDenyList            → Per-user deny list
├── serviceSettings         → Service enablement and read-only flags
├── allowedSites            → SharePoint site allowlist
├── UserEmailSettings       → Per-user email output mode (draft or send)
├── EmailOutputModePolicy   → Admin-enforced draft mode, tenant-wide or per user
└── OutboundPolicy          → Admin limits on invitations, response comments and Teams sends
      │
      ▼
Microsoft Graph
```

### The authentication model

Each user authenticates once through the standard Microsoft sign-in page. The resulting refresh token is held in the MSAL cache in Azure Table Storage, so sessions survive container restarts and redeploys without forcing everyone to sign in again.

Because every token is **delegated**, the server's reach is bounded by the user's own permissions. A user who cannot open a SharePoint site cannot reach it through this server either. There are no application (app-only) Graph permissions anywhere in the registration, which is what rules out a back-door service account with tenant-wide access. A deployment that turns on chosen sites for the retrieval index has one application permission, on a different identity, described below; everything people and agents use is still delegated.

When [index grants](docs/index-grants.md) are turned on, a second copy of this server, which answers nobody, reads the mail of each person who opts in, for as long as they chose. It reads through a separate app registration that holds delegated `Mail.Read` and nothing else, so it can't send, write or delete, and it never holds anyone's sign-in session. Nothing an agent or a request can reach uses a grant, and the grant ends when the person opts out, signs out everywhere, leaves, or reaches the end of the lifetime they picked. That registration has no application permissions either.

When [chosen sites](docs/index-sites.md) are turned on, the same copy also reads the shared sites an administrator picks, with its own managed identity. That identity holds Graph's `Sites.Selected` permission and the read role on those sites only. It is the one application permission in the deployment, it is never attached to the copy that answers people, and what it reaches is confirmed by an audit an administrator runs with their own sign-in, by a tripwire before every sync cycle that tries a site, a mailbox and a OneDrive it was never given, and by alerts on any new permission. It holds nobody's sign-in and can't write. Two limits come with it: Conditional Access doesn't apply to a managed identity, and a token taken from it can't be revoked, so it reads the chosen sites for up to 24 hours from wherever it was taken unless the sites' grants are removed first.

Calls carry a random session token issued at sign-in (`Authorization: Bearer`, or the `mcp_session` cookie in the browser). The server stores only a keyed HMAC of it and looks the session up by that hash; a client-supplied user ID is never trusted. A request with no valid session gets no Graph access, and no request reaches the sync copy at all. The admin API (`/api/manage/*`) takes only the admin UI's browser session: a short-lived, HttpOnly `mcp_console` cookie set at interactive sign-in, so the token an MCP client holds is not an admin credential.

What the server protects, its trust boundaries, and the known gaps are in the [threat model](docs/threat-model.md).

### Deny lists are enforced on both surfaces

Every tool call passes through the deny list before it reaches Graph, and the same check runs on the HTTP routes and on the MCP `tools/call` path. Neither surface can be used to bypass the other. This matters because the REST routes and the MCP endpoint are two doors into the same building; enforcing on one only would be theatre.

---

## Access controls

**Two-tier deny list.** Tier 1 is global and administrator-managed: folders, paths, and calendars blocked for everyone. Tier 2 is per-user and self-managed, so an individual can hide their own folders from AI without asking an administrator. A user's tier 2 entries also apply when a delegate's agent opens that user's mailbox through `mailboxId`. They do not apply to a calendar the user has shared into someone else's calendar list, which that person reaches under their own calendar ID and name. To hide a shared calendar from every agent, use a tier 1 entry. Calendar entries match by calendar ID *or* display name, so a shared calendar such as "HR" or "Executive" can be blocked by name across every calendar tool. Planner entries name a plan by ID or title and block every bucket and task in it; they are added in the admin console, since there is no plan browser for personal entries. The OneNote page tools match notebook and section entries by ID or name and block every page in them.

**Per-service read-only mode.** The `readOnlyServices` setting keeps a service readable while refusing all of its write tools. Those write tools are also hidden from the MCP tool list, so a read-only service advertises only what it will actually do. The use case it was built for: let an agent read a calendar for scheduling context without letting it create, modify, or delete events.

**Agent keys.** A user can mint a key for an app or agent they run that reaches the server as them with less than they have: a subset of their services, some of those read-only, for SharePoint a subset of sites, and its own folder, mail-folder and calendar blocks on top of the owner's. The key resolves to a delegated session of its owner, so it is never a new identity and never wider than the owner, and a Global Admin can tighten or switch off every key at once. Each key has an expiry the owner chooses, up to a maximum the admin sets (a year by default), and a reminder lands on the owner's calendar before it. Owners edit their own keys in place; an admin can narrow or revoke any key, and can make keys narrow-only for everyone. It cannot reach the admin API, change email settings, or sign its owner out. Design, lifecycle and routes: [agent API keys](docs/agent-api-keys.md).

**Draft mode, and enforcing it.** Every user starts in draft mode, where AI-composed email lands in Drafts for a person to send. A user switches to send mode themselves, in the web UI under **My Email Settings** (`POST /api/mail/settings`). The agent cannot: `set_email_output_mode` only tightens the mode to draft, and a request for `send` is refused, pointed at the web UI, and logged as denied. Without that, an injected prompt would need only two calls, switch to send and then send. A Global Admin can also enforce draft mode for the tenant or for one user, which takes the choice away from the user as well. While enforced, the effective mode is draft whatever the user chose, `send_draft` refuses, and both mode-change paths (the MCP tool and `POST /api/mail/settings`) refuse and log the attempt as denied. Only the admin UI lifts it.

**Outbound policy.** Draft mode holds email only. Calendar invitations, comments on meeting responses and Teams messages are delivered the moment the tool runs, and Graph has no draft state to hold them in. A Global Admin can set each of these three channels, tenant-wide or for one user, to *allow* (the default), *internal only*, or *block*:

- **Calendar invitations**: `create_event` with attendees, `update_event` on a meeting the user organizes (anything but a free/busy change notifies the attendees), and `move_event`, which re-sends the invitations. `force=true` on `move_event` does not get past the policy.
- **Comments on meeting responses**: `respond_to_event` with a `comment` that is sent to the organizer. A plain accept, tentative or decline, or a response with `sendResponse: false`, is not affected.
- **Teams messages**: `send_chat_message` and `send_channel_message`.

*Internal only* refuses the call when any recipient is outside the organization: an address whose domain is not one of the tenant's verified domains (read from `/organization`, exact match), or a Teams member whose home tenant is another tenant. *Block* refuses whenever anyone would be notified. Either way the agent is told to have the user act in Outlook or Teams, and the refusal is logged as denied. A per-user setting can tighten the tenant-wide one but not loosen it, and the policy fails closed: if the policy, the domain list or the recipient list cannot be read, the call is refused. Set it under **Outbound Policy** in the admin UI, per user under **User Management**, or through `GET`/`POST /api/manage/outbound-policy`. *Internal only* for Teams needs the two member-read permissions marked optional in the [permission table](#delegated-graph-permissions); without them every Teams send is refused under that setting.

**SharePoint site allowlist.** Once the list has any entry, sites must be explicitly allowed rather than blocked, so a newly created site is not reachable by default. An empty list allows every site, so add at least one site before users sign in if you want a closed posture.

**Default deny lists per deployment.** `DEFAULT_MAIL_DENY_FOLDERS` and `DEFAULT_SHAREPOINT_DENY_PATHS` apply on top of the table-managed lists, which gives a new instance a safe baseline before an administrator has configured anything.

**Blocked sensitivity labels.** An administrator lists Purview label ids, and any file, message, attachment or event carrying one is refused before its content reaches an agent, failing closed when the label can't be read. Users can add labels but not remove the administrator's; `DEFAULT_BLOCKED_SENSITIVITY_LABELS` sets a deployment default. See [docs/sensitivity-labels.md](docs/sensitivity-labels.md) for what is and isn't covered.

---

## Deploying your own instance

You need an Azure subscription and an Entra ID tenant you can register an application in. The instance runs entirely inside your own tenant; nothing routes through a third party.

### 1. Azure resources

Create a resource group, an Azure Container Registry, a storage account, and a Container App. Naming is yours to choose; record the names because they become the environment block of your deploy workflow.

The Bicep templates under `infra/` provision this. `infra/main.bicep` is the full-stack template (storage account and tables, Key Vault, registry, identities, Log Analytics with the audit table and its data collection rule, Application Insights, environment, Container App); `infra/container-app.bicep` is the same without the storage account, for a deployment that brings its own. Both put the client secret and the two application keys in Key Vault and bind them to the Container App as Key Vault references, and both reach Table Storage with the app's managed identity instead of an account key; `main.bicep` also turns shared-key access off on the account it creates. Entra setup, in order, with verification checkpoints: [`docs/entra-setup.md`](docs/entra-setup.md).

### 2. Entra app registration

See [Entra ID app registration and permissions](#entra-id-app-registration-and-permissions) below. This is the step with the most detail and the one most likely to bite you, so read it rather than skimming.

### 3. Build and deploy

```bash
# The image carries no tenant configuration; the app reads it at runtime.
docker build --platform linux/amd64 \
  -t <acr-server>/<app-name>:<tag> .

docker push <acr-server>/<app-name>:<tag>

az containerapp update \
  --name <app-name> \
  --resource-group <resource-group> \
  --image <acr-server>/<app-name>:<tag>
```

### 4. Set secrets

Container App environment variables **must** use secret references rather than plain-text values, so the client secret never appears in the revision definition. The Bicep templates create the client secret and the application keys as Key Vault references; deploying them is the recommended path. Setting a secret by hand with a literal value turns a reference back into a plain Container App secret, so for those three use a reference (see "Application keys" in [`docs/operations-runbook.md`](docs/operations-runbook.md)):

```bash
az containerapp secret set --name <app> --resource-group <rg> \
  --secrets azure-client-id="<value>" \
  azure-client-secret="keyvaultref:<versioned-secret-uri>,identityref:<runtime-identity-resource-id>" ...
```

Secrets are picked up by a new revision, so follow this with an `az containerapp update --image ...`.

### 5. Verify

Sign in at `https://<your-host>/api/auth/login`, confirm a session appears at `/api/manage/sessions`, and exercise one tool per service you enabled. A deployment that authenticates but returns nothing usually means consent is incomplete; see the troubleshooting note in the permissions section.

---

## Entra ID app registration and permissions

### Create the registration

In the Azure portal, go to **Microsoft Entra ID → App registrations → New registration**.

- **Name:** anything you like, for example `m365-mcp`.
- **Supported account types:** *Accounts in this organizational directory only* for a single-tenant instance. Choose multi-tenant only if you intend to serve users from other tenants through admin consent.
- **Redirect URI:** leave blank for now.

Record the **Application (client) ID** and **Directory (tenant) ID**. These become `AZURE_CLIENT_ID` and `AZURE_TENANT_ID`.

### Redirect URIs

Under **Authentication → Add a platform → Web**, add one redirect URI per environment:

| Environment | Redirect URI |
|---|---|
| Local development | `http://localhost:7071/api/auth/callback` |
| Deployed instance | `https://<your-host>/api/auth/callback` |

Also enable **ID tokens** under *Implicit grant and hybrid flows*, and set the logout URL to `https://<your-host>/api/auth/logout`.

### Client secret

Under **Certificates & secrets → Client secrets → New client secret**, create a secret with a 24-month expiry and copy the **Value** immediately; it is never shown again. This becomes `AZURE_CLIENT_SECRET`. Diarise the rotation, because expiry takes the whole instance down at once.

### Delegated Graph permissions

All permissions are **delegated**. There are no application permissions on this registration, by design. The optional chosen-sites feature uses a separate managed identity on the sync copy, set up in [chosen sites](docs/index-sites.md), not this registration.

Add these under **API permissions → Add a permission → Microsoft Graph → Delegated permissions**, then click **Grant admin consent** once for the whole set.

| Permission | Backs |
|---|---|
| `openid`, `profile`, `offline_access` | Sign-in and refresh tokens |
| `User.Read` | The signed-in user's own profile |
| `User.ReadBasic.All` | Resolving other users' basic profiles |
| `Directory.Read.All` | Detecting whether the signed-in user is a Global Administrator. The admin view reads the user's directory roles via `/me/transitiveMemberOf`. This is the one tool-independent scope carried in `GRAPH_SCOPES` (see the note below). |
| `Mail.ReadWrite` | Mail read, draft, move, delete |
| `Mail.ReadBasic` | Enumerating delegated mailboxes |
| `Mail.Send` | Sending mail and dispatching drafts |
| `MailboxSettings.Read` | Working hours and time zones for scheduling |
| `Calendars.ReadWrite` | Calendar read and write |
| `Calendars.Read.Shared` | Colleagues' free/busy for `get_schedule` |
| `Place.Read.All` | Conference room mailboxes for `list_rooms` ([Calendar resources](docs/calendar-resources.md)) |
| `Sites.ReadWrite.All` | SharePoint sites |
| `Files.ReadWrite.All` | OneDrive and SharePoint files |
| `Contacts.ReadWrite` | Contacts |
| `Notes.ReadWrite.All` | OneNote |
| `Team.ReadBasic.All` | Listing Teams |
| `Channel.ReadBasic.All` | Listing channels |
| `ChannelMessage.Read.All` | Reading channel messages |
| `ChannelMessage.Send` | Posting to a channel |
| `ChatMessage.Send` | Sending 1:1 and group chat |
| `ChatMember.Read` | Optional: checking chat members when the outbound policy limits Teams messages to internal recipients |
| `ChannelMember.Read.All` | Optional: checking channel members for the same setting |
| `Tasks.ReadWrite` | Planner plans, buckets and tasks |

`Place.Read.All`, `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `ChannelMember.Read.All`, and `Directory.Read.All` require administrator consent. Granting consent once for the tenant covers the rest, so individual users see no consent prompt on first sign-in.

Trim this list to the services you actually intend to enable. If you are not deploying the Teams tools, leave the Teams permissions off the registration entirely; a permission not granted is one that cannot be misused. The same goes for `Tasks.ReadWrite` and Planner.

### The part that catches people: requested scopes are a subset of granted scopes

`GRAPH_SCOPES` in `src/services/graphClient.ts` is **not** the list of permissions the tools use. It is the much shorter list MSAL names when requesting a token.

This works because on the Entra v2.0 endpoint an access token carries *every* delegated permission consented for that resource, not only the ones named in the request. Calendar, OneNote, Teams, and Planner all rely on this: none of their scopes appears in `GRAPH_SCOPES`, and the tools work anyway because the permissions are granted on the app registration.

Two consequences, both of which have caused real outages:

> **Do not add tool permissions to `GRAPH_SCOPES`.** Adding a scope the tenant has not consented to makes `acquireTokenSilent` request it and throw `interaction_required`, which breaks *every* tool call for *every* already-signed-in user. New permissions belong on the app registration, not in this array. Once consent lands, they flow into the token on the next silent refresh with no re-login.

> **Everything in `GRAPH_SCOPES` must be consented before first sign-in.** The reverse of the same rule. If a scope is requested but not granted, authentication fails for everyone rather than degrading to a smaller tool set.

At the time of writing `GRAPH_SCOPES` contains `Sites.ReadWrite.All`, `Files.ReadWrite.All`, `Mail.ReadWrite`, `Mail.ReadBasic`, `User.Read`, `Contacts.ReadWrite`, and `Directory.Read.All`. This list and the permission table above are checked against the source array by `src/__tests__/scopeDocDrift.test.ts`, which fails CI if any scope in `GRAPH_SCOPES` is missing from the table or from this sentence, so the two cannot silently drift. Every scope named here therefore requires admin consent before first sign-in, `Directory.Read.All` included.

### Multi-tenant instances

A multi-tenant registration lets users from other tenants sign in after their own administrator consents:

```
https://login.microsoftonline.com/organizations/adminconsent?client_id=<your-client-id>
```

Single-tenant instances need no such URL. Prefer single-tenant unless you have a specific reason not to; it is the tighter boundary.

---

## Configuration reference

Copy `.env.example` to `.env` for local work, or set these as Container App secret references in production.

| Variable | Required | Purpose |
|---|---|---|
| `AZURE_CLIENT_ID` | Yes | Entra application (client) ID |
| `AZURE_CLIENT_SECRET` | Yes | Entra client secret |
| `AZURE_TENANT_ID` | Yes | Entra directory (tenant) ID |
| `OAUTH_REDIRECT_URI` | Yes | Must match a registered redirect URI exactly |
| `FRONTEND_URL` | Yes | Base URL of the admin UI, used for post-login redirects |
| `AZURE_STORAGE_TABLE_ENDPOINT` | Production | Table endpoint of the storage account (`https://<account>.table.core.windows.net`). The server authenticates with its managed identity, so the account can run with shared-key access off. Takes precedence over the connection string. Set by the Bicep |
| `AZURE_STORAGE_IDENTITY_CLIENT_ID` | With the endpoint | Client ID of the user-assigned identity holding Storage Table Data Contributor on the account. Unset uses the system-assigned identity. Set by the Bicep |
| `AZURE_STORAGE_CONNECTION_STRING` | No | Account-key connection string, used only when `AZURE_STORAGE_TABLE_ENDPOINT` is unset: local development and instances whose infra predates it. Both unset falls back to the Azurite emulator |
| `AUDIT_LOG_RETENTION_DAYS` | No | Days of `auditLog` rows to keep. Older rows are purged about once a day while the server is in use. Defaults to `365`; `0` keeps every row. See the operations runbook |
| `SETTINGS_BACKUP_BLOB_ENDPOINT` | Production | Blob endpoint of the settings snapshot account (`https://<account>.blob.core.windows.net`). The server writes a full snapshot of every policy and per-person setting there after each change, at startup and hourly, with the same managed identity as storage. Unset turns backup off, and the admin console says so. Set by the Bicep. See [settings backup](docs/settings-backup.md) |
| `SETTINGS_BACKUP_CONTAINER` | No | Container for snapshots. Defaults to `settings-snapshots` |
| `SETTINGS_BACKUP_RETENTION_DAYS` | No | The retention the snapshot account was deployed with, shown in the admin console. Informational; the account's retention policy is what keeps snapshots. Set by the Bicep |
| `SETTINGS_BACKUP_DIR` | No | Local directory for snapshots when no endpoint is set. Local development only |
| `MAX_READ_FILE_BYTES` | No | Largest file, in bytes, that `read_file` and `read_onedrive_file` (MCP and REST) will return. Both read the whole file into memory and return it inline, so a larger file is refused from its metadata size before any bytes are downloaded, and the download stops if the streamed bytes cross the cap. The refusal names the file size and the cap; REST returns `413`. Defaults to `157286400` (150 MB, the Graph attachment limit); unset, `0` or invalid values use the default |
| `LABEL_LISTING_DEADLINE_MS` | No | With a sensitivity label blocked, the longest one attachment list (`get_attachments` without `attachmentId`, or its REST route) spends reading labels, from the parent message's label read on. An attachment it cuts off is dropped. Defaults to `60000`; unset, `0` or invalid values use the default ([docs/sensitivity-labels.md](docs/sensitivity-labels.md#cost)) |
| `LABEL_LISTING_MAX_TOTAL_BYTES` | No | With a sensitivity label blocked, the most bytes one attachment list pulls, across all its attachments, to read their labels. An attachment past it is dropped. Defaults to `67108864` (64 MiB); unset, `0` or invalid values use the default |
| `INDEX_SYNC_ENABLED` | No | `true` turns on the batch read and batch check an outside retrieval index's sync uses. Internal functions with no tool or route; nothing calls them until a sync loop is deployed. Unset or anything else is off. See [index batch read and check](docs/index-batch.md) |
| `SEARCH_BY_MEANING_ENABLED` | No | `true` turns on the `search_by_meaning` tool. Unset or anything else is off: the tool is not listed and a call to it is an unknown tool. See [search by meaning](docs/search-by-meaning.md) |
| `SEARCH_BY_MEANING_BACKEND` | No | `index` (default) or `work_iq` (not built; answers by keyword). Anything else answers by keyword |
| `SEARCH_BY_MEANING_INDEX_URL` | With the index | HTTPS base address of the outside index. Unset or not `https` makes the index unavailable, and answers are by keyword |
| `SEARCH_BY_MEANING_INDEX_AUDIENCE` | With the index | The index's Entra audience; the managed identity's token is for `{audience}/.default` |
| `SEARCH_BY_MEANING_INDEX_IDENTITY_CLIENT_ID` | No | Client ID of a user-assigned identity to call the index with. Unset uses the system-assigned identity |
| `TEXT_EXTRACT_MAX_INPUT_BYTES` | No | Largest file, in bytes, that `format: "text"` will extract text from; a larger one is refused and is still readable as raw bytes. Default `20971520` (20 MiB). See [threat model section 12](docs/threat-model.md#12-text-extraction-from-untrusted-files) |
| `TEXT_EXTRACT_TIMEOUT_MS` | No | Wall-clock limit on one extraction; the parser process is killed when it passes it. Default `20000` |
| `TEXT_EXTRACT_MAX_MEMORY_MB` | No | Resident memory one extraction's parser process may use before it is killed. Default `320`. Its V8 heap is capped at three quarters of this |
| `TEXT_EXTRACT_MAX_CHARS` | No | Most characters of text one extraction returns; longer text is cut and the response says `truncated: true`. Default `1000000` |
| `TEXT_EXTRACT_CONCURRENCY` | No | Extractions one replica runs at once. Default `1`; up to four more per slot wait, and beyond that a call is refused as busy. Each one is a separate process using up to `TEXT_EXTRACT_MAX_MEMORY_MB`, so raise this only with the replica's memory |
| `RATE_LIMIT_<ROUTE>_PER_MINUTE` | No | Requests per client address per minute, per replica, on the unauthenticated routes. `<ROUTE>` is `LOGIN` (default `30`), `DEVICE` (`10`), `INSTALL_POLL` (`120`), `INSTALL_CONFIRM` (`30`) or `MCP` (`1200`); `0` turns that route's limiter off. See the operations runbook |
| `MCP_MAX_BODY_BYTES` | No | Largest request body `/api/mcp` will read, in bytes, checked against `Content-Length` and again against the body itself before it is parsed or authenticated. Default `16777216` (16 MiB), which fits one 10 MB local file inlined by the shim. Set a matching or lower limit at the ingress; see the operations runbook |
| `RATE_LIMIT_TRUSTED_PROXY_HOPS` | No | Proxies in front of the app that append to `X-Forwarded-For`. Default `1`, the Container Apps ingress; set `2` behind Front Door or an Application Gateway. Also decides the client IP recorded on audit rows |
| `FUNCTIONS_REQUEST_BODY_SIZE_LIMIT` | No | Largest request body the Functions host accepts, in bytes; larger gets `413` before any handler runs. Host default `104857600` (100 MB). Production sets it equal to `MCP_MAX_BODY_BYTES` (`16777216` by default), and raises both together. See the operations runbook, production ingress |
| `DEFAULT_MAIL_DENY_FOLDERS` | No | Comma-separated mail folder names always denied, matched by display name, case-insensitively |
| `DEFAULT_SHAREPOINT_DENY_PATHS` | No | Comma-separated SharePoint path prefixes always denied |
| `DEFAULT_BLOCKED_SENSITIVITY_LABELS` | No | Comma-separated Purview sensitivity label ids (GUIDs) always blocked, on top of the admin-managed list ([docs/sensitivity-labels.md](docs/sensitivity-labels.md)) |
| `MCP_INSTANCE_NAME` | No | Display name shown in the admin UI, the `initialize` response, and the generated extension bundle (also derives the bundle's slug and keychain service name). Defaults to `M365 MCP` |
| `EXTENSION_LEGACY_KEYCHAIN_PREFIX` | No | Keychain service prefix an earlier release of the desktop extension saved its session under, ending in a dot (for example `com.fabrikam.`). Set it only if your instance once shipped the extension under another prefix: an updated extension then finds the saved session there and moves it to the current name instead of asking every user to sign in again. Leave it unset on a new instance |
| `MCP_RUN_MODE` | No | `sync` runs the sync-only copy: `GET /health` is the only route, and the application keys are not required. Unset, empty or `answer` is the answering copy. Any other value stops the container at startup. See `docs/sync-copy.md` |
| `MCP_SESSION_HMAC_KEY` | Yes | 64-hex-char key that hashes session tokens at rest. Generate with `openssl rand -hex 32`; never reuse across tenants. The container refuses to start if it is missing or malformed, except in the sync-only copy, which does not use it |
| `MCP_DATA_ENCRYPTION_KEY` | Yes | 64-hex-char AES-256-GCM key for access tokens and the MSAL cache at rest. Same generation and startup rules. Rotating it signs every user out; see "Application keys" in `docs/operations-runbook.md` |
| `MCP_ENVELOPE_REQUIRE_AAD` | After upgrade | `true` refuses credential envelopes written before row binding. Unset, the server still reads and rebinds them, so set it once existing rows have been rebound; the admin console's Readiness panel shows it as open until then. See "Credential envelope row binding" in `docs/operations-runbook.md` |
| `MCP_SESSION_REQUIRE_IDENTITY_BINDING` | After upgrade | `true` refuses session envelopes not bound to the row's identity columns. Same migration and the same Readiness panel as `MCP_ENVELOPE_REQUIRE_AAD`; set both together |
| `APPLICATIONINSIGHTS_CONNECTION_STRING` | No | Forwards console output and exceptions to the tenant's own Application Insights resource |
| `GIT_SHA` | Set by the build | Reported by `GET /health` so a probe can assert which commit is running |

---

## Connecting a client

Each instance serves its own installers. They sign you in through the browser, save a small local shim, store the session token in the OS credential store (macOS Keychain, Windows DPAPI, libsecret on Linux, or a 0600 file under `~/.m365-mcp/` where none is available), and write the Claude Desktop and Claude Code configs. The configs name the store, not the token. Each installer shows a confirmation code before the browser opens; after you sign in, the browser asks for it, and the session reaches the installer only once it matches. A sign-in link you did not start yourself ends at that page, so close it.

```bash
curl -fsSL https://<your-host>/install.sh | bash        # macOS
```

```powershell
iwr -useb https://<your-host>/install.ps1 | iex         # Windows
```

Claude Desktop users can install the extension from `https://<your-host>/install` instead. Claude Cowork sessions use that extension too; [docs/claude-cowork.md](docs/claude-cowork.md) covers the install and the instructions block that makes this server the source of truth.

The shim (`src/install/m365-mcp-shim.js`, served at `/install/m365-mcp-shim.js`) is the stdio process the MCP client launches. It forwards JSON-RPC to `/api/mcp` with your session token, and needs only Node.js 18 or later. It also lets `create_draft`, `send_mail` and `update_message` attachments, and `write_onedrive_file`, name a local file by path instead of carrying base64, so the file never passes through the model's context. Local reads are limited to `~/Downloads`, `~/Documents` and the OneDrive sync folders, refuse hidden files, and cap at 10 MB. Set `M365_MCP_ATTACH_ROOTS` in the entry's `env` to change the folders.

To configure a client by hand, download the shim, give it the session token on stdin, and point the client at the store by name:

```bash
printf '%s' "$SESSION_TOKEN" | node /path/to/m365-mcp-shim.js --store-token m365
```

```json
{
  "mcpServers": {
    "m365": {
      "command": "node",
      "args": [
        "/path/to/m365-mcp-shim.js",
        "--streamableHttp", "https://<your-host>/api/mcp",
        "--token-store", "m365"
      ]
    }
  }
}
```

The shim also accepts `"--header", "Authorization:Bearer <session-token>"` in place of `--token-store`, but that puts the token in the config file in plaintext. Set `M365_MCP_TOKEN_STORE=file` to skip the OS store and use the 0600 file.

---

## Tool reference

### Mail and Exchange (17 tools)

| Tool | Method | Description |
|---|---|---|
| `list_mailboxes` | Read | List accessible mailboxes |
| `list_folders_mail` | Read | List mail folders, deny-list filtered |
| `create_mail_folder` | Write | Create a mail folder, top-level or nested |
| `rename_mail_folder` | Write | Rename a mail folder |
| `move_mail_folder` | Write | Move a mail folder under a new parent |
| `search_mail` | Read | Search messages by text, or by `participant` / `from` / `to` address. `match` decides whether `q` is one exact phrase (default), all of its words in any order, or any of them. Reports which fields were searched, how results are ordered and which `match` ran |
| `list_messages` | Read | Newest N messages in a mailbox or folder, newest first, optionally `since` a date |
| `read_message` | Read | Fetch full message content. `includeHeaders: true` adds the message's internet headers (`Received` chain, authentication results, sender-added headers). Takes a message's default id or its immutable id, and reports the immutable one ([immutable message ids](docs/index-change-feed.md#immutable-message-ids)) |
| `get_attachments` | Read | List or download attachments. Takes either message id form, as `read_message` does |
| `create_draft` | Write | Create a new draft, never sends. Attachments inline or from OneDrive/SharePoint by item ID, including images embedded in an HTML body by `contentId` |
| `reply_to_message` | Write | Draft a threaded reply to the sender |
| `reply_all_to_message` | Write | Draft a threaded reply to everyone |
| `forward_message` | Write | Draft a threaded forward |
| `send_mail` | Write | Compose and send, or save to Drafts, per the user's output mode |
| `send_draft` | Write | Send an existing draft |
| `move_message` | Write | Move a message between folders |
| `delete_message` | Delete | Delete a message |

**No Outlook signature is added.** Outlook adds signatures in its own client, and Graph can't read them, so put the signature in the body yourself. A logo goes in as an attachment with a `contentId`, referenced from an HTML body as `cid:`. See [docs/mail-signatures.md](docs/mail-signatures.md), which also covers replies.

**Replying properly matters more than it looks. A reply built with `create_draft` carries an `RE:` subject and pasted-in text, but no quoted history and, more damagingly, no `In-Reply-To` or `References` headers. The recipient's mail client files it as a brand new conversation instead of collapsing it into the thread they started. Nothing about this is visible from the sending side, since your own Sent folder looks correct either way.

`reply_to_message`, `reply_all_to_message`, and `forward_message` wrap Graph's `createReply`, `createReplyAll`, and `createForward`. Each returns a draft with the quoted original already below your text and the threading headers set correctly. Use them, then `send_draft`.

**Searching for who a message went to is not a text search.** `search_mail` with only `q` matches subject, body and sender. In Sent Items the sender is always you, so a counterparty's address in `q` finds nothing on a folder-scoped search, and Graph reports that empty result with HTTP 200. Pass `participant` or `to` instead. `q` is one exact phrase unless you pass `match`, so a two-word query and the same words reversed find different mail; pass `match: "all"` to require every word in any order. Mailbox-wide search is relevance-ranked, so the first N results are not the newest N; use `list_messages` for "what went out since Tuesday". Both tools report `strategy`, `ordering`, `searchedFields` and, on a folder scan, `scanHorizon` and `scanComplete`, so a caller can tell an exhaustive miss from a bounded one.

`get_email_output_mode` reports whether `send_mail` delivers immediately or lands in Drafts for review. `set_email_output_mode` accepts `draft` only: it can tighten the mode but never loosen it, so `send` is refused with a pointer to **My Email Settings** in the web UI, where the user switches it themselves. When an administrator enforces draft mode, `get_email_output_mode` reports `enforced: true` and `set_email_output_mode` refuses even `draft`; see [Access controls](#access-controls).

### Calendar (8 tools)

| Tool | Method | Description |
|---|---|---|
| `list_calendars` | Read | List the user's calendars |
| `create_calendar` | Write | Create a calendar |
| `list_events` | Read | List events, filterable by date range |
| `create_event` | Write | Create an event with attendees |
| `update_event` | Write | Update event details |
| `delete_event` | Delete | Delete an event |
| `move_event` | Write | Move an event between calendars by copy-then-delete. Not atomic; refuses attendee events without `force`, and refuses non-organizer and single-occurrence events |
| `respond_to_event` | Write | Accept, tentatively accept, or decline an invite |

Writes that notify other people (`create_event` and `update_event` on a meeting with attendees, `move_event`, and `respond_to_event` with a comment) are subject to the [outbound policy](#access-controls).

Scheduling helpers `get_schedule`, `find_meeting_times`, and `list_rooms` round out the calendar surface.

### SharePoint (9 tools)

| Tool | Method | Description |
|---|---|---|
| `list_sites` | Read | Enumerate accessible sites |
| `list_folders` | Read | List folder children, with files when `includeFiles=true`; `offset` pages large folders |
| `read_file` | Read | Fetch file content as text or base64. Refused over `MAX_READ_FILE_BYTES` |
| `search_sharepoint` | Read | Full-text search |
| `write_sharepoint_file` | Write | Upload or overwrite |
| `delete_sharepoint_file` | Delete | Delete a file |
| `create_sharepoint_folder` | Write | Create a folder |
| `list_sharepoint_lists` | Read | List SharePoint lists in a site |
| `list_sharepoint_list_items` | Read | List items, `offset` pages deep lists |

### OneDrive (6 tools)

| Tool | Method | Description |
|---|---|---|
| `list_onedrive` | Read | List files and folders with type, size, and mime |
| `read_onedrive_file` | Read | Fetch file content as text or base64. Refused over `MAX_READ_FILE_BYTES` |
| `write_onedrive_file` | Write | Create or overwrite |
| `create_onedrive_folder` | Write | Create a folder |
| `move_onedrive_item` | Write | Move or rename |
| `delete_onedrive_item` | Delete | Delete a file or folder |

### Contacts (7 tools)

| Tool | Method | Description |
|---|---|---|
| `search_contacts` | Read | Search or list contacts, returning the full field set |
| `create_contact` | Write | Create a contact with notes, categories, all three postal addresses, and secondary fields |
| `update_contact` | Write | Update fields; only provided fields change |
| `delete_contact` | Delete | Delete a contact |
| `list_contact_folders` | Read | List contact folders; the default reports as `contacts-root` |
| `create_contact_folder` | Write | Create a folder, top-level or child |
| `create_contacts_batch` | Write | Bulk-create via Graph `$batch`, chunked at 20 per request, with per-entry results |

Notes, categories, and postal addresses round-trip: anything written reads back through `search_contacts`. Category tags are the practical hook for tagging an imported set and later finding or bulk-removing it.

### OneNote (9 tools)

| Tool | Method | Description |
|---|---|---|
| `list_notebooks` | Read | List notebooks |
| `create_notebook` | Write | Create a notebook |
| `list_sections` | Read | List sections |
| `create_section` | Write | Create a section |
| `create_onenote_page` | Write | Create a page from HTML |
| `list_onenote_pages` | Read | A section's pages with title, ID and last-modified time, newest first |
| `read_onenote_page` | Read | A page's content as HTML, with the element IDs `update_onenote_page` targets, or as plain text |
| `search_onenote_pages` | Read | Pages whose title contains a query, in one section or every notebook |
| `update_onenote_page` | Write | Append, prepend, insert or replace HTML at the body, the title, or an element on a page |

The page tools resolve every page to its section and notebook and refuse it when either is on the deny list, by ID or by name, before any content is read or written; search results from blocked sections or notebooks are dropped. Because that filtering happens after Graph pages the results, `list_onenote_pages` and `search_onenote_pages` return a `nextSkip` whenever `truncated` is true; pass it as `skip` on the next call, since a page can come back with fewer than 100 items, or none, and still have more after it. `search_onenote_pages` matches titles only, because Graph has no full-text search over OneNote content for work and school accounts. Without a `sectionId` it searches every notebook, which Graph can refuse for an account with a very large number of sections. `update_onenote_page` is a write tool, so read-only mode for OneNote and read-only agent keys hide it. Everything here runs on the delegated `Notes.ReadWrite.All` the OneNote service already needs.

### Teams

`list_teams`, `list_channels`, `send_channel_message`, and `send_chat_message`. These need the four Teams permissions on the registration; leave them ungranted to disable the surface. The two send tools are subject to the [outbound policy](#access-controls).

### Planner (10 tools)

| Tool | Method | Description |
|---|---|---|
| `list_planner_plans` | Read | Plans shared with the user, or owned by a Microsoft 365 group (a Team's ID is its group ID) |
| `list_planner_buckets` | Read | A plan's buckets, in board order |
| `list_planner_tasks` | Read | Tasks in a plan or bucket, or the user's own tasks across plans; `includeCompleted: false` for open work |
| `get_planner_task` | Read | One task with its description and checklist |
| `create_planner_plan` | Write | Create a plan owned by a group the user belongs to |
| `create_planner_bucket` | Write | Add a bucket, first on the board |
| `update_planner_bucket` | Write | Rename a bucket |
| `create_planner_task` | Write | Create a task with bucket, dates, status, priority, assignees (at most 20, Planner's limit) and description |
| `update_planner_task` | Write | Change any of those; `assigneeIds` replaces the set, an empty string clears a date |
| `delete_planner_task` | Write | Delete a task |

These need `Tasks.ReadWrite` on the registration, and the tenant has to switch the `planner` service on: it is off by default, like every service but mail and SharePoint. Assignees can be given as email addresses, which are resolved to user IDs through `User.ReadBasic.All`. Status and priority use the names the Planner UI shows (`notStarted`, `inProgress`, `completed`; `urgent`, `important`, `medium`, `low`), and a bare date such as `2026-11-20` is stored at 12:00 UTC so it shows as that day across the Americas, Europe and most of Asia. Dates must be ISO 8601 and real calendar dates; anything else, `2026-02-31` or `03/04/2026` included, is refused rather than reinterpreted, and a date-time with no offset is read as UTC. Planner refuses an update or delete without the item's current ETag; the tools read it immediately before writing, so the agent never handles one, and an edit that races someone else's still fails with Graph's 412. Assigning a task notifies the assignee and everything written to a plan is visible to its group's members, guests included. The [outbound policy](#access-controls) does not cover Planner, so read-only mode or the deny list is the control for a plan an agent should not write to.

---

## Local development

```bash
npm install
cp local.settings.json.example local.settings.json
# Edit local.settings.json with your Entra app credentials and two fresh
# application keys (`openssl rand -hex 32` each); the host will not start without them

# Table Storage emulator
npx azurite --tableHost 127.0.0.1

npm run build
npm run start

# Admin UI, in a second terminal
npm run dev:admin
```

`docker compose up` runs the whole stack in containers, Azurite included, if you would rather not install the Functions runtime locally.

Run `npm test` and `npm run test:admin` before opening a pull request; `AGENTS.md` has the full check list.

---

## License

Copyright (C) 2026 Standard Gauge, LLC.

Licensed under the GNU Affero General Public License, version 3. See [LICENSE](LICENSE)
for the full text.

The network clause is deliberate: if you run a modified version of this server as a service, you owe your users the source of your modifications. Running it unmodified inside your own organisation carries no such obligation, which is the ordinary case for a company deploying it for its own staff.

This is the licence the project keeps. There is no proprietary edition, no commercial licence on offer, and no plan to relicense. That is what makes contributing simple: because nobody needs rights beyond the AGPL, a contribution needs no copyright assignment and no contributor licence agreement, only a sign-off. See [CONTRIBUTING.md](CONTRIBUTING.md).
