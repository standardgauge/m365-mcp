# Changelog

What changed in each release of this server, and what a deployment has to do
before it moves to it. The format is [Keep a Changelog 1.1.0](https://keepachangelog.com/en/1.1.0/),
with one group added for deployers, and versions follow
[Semantic Versioning](https://semver.org/spec/v2.0.0.html) as defined for this
project in [docs/releasing.md](docs/releasing.md). `scripts/release-check.sh`
checks this file's structure on every pull request.

Read **Upgrade notes** first. Anything there is an action a deployment takes
before or while it rolls forward: a Graph permission to consent, a setting to
add or rename, a Bicep change to apply. A release with no Upgrade notes rolls
forward on its image alone.

## [Unreleased]

### Upgrade notes

- This release speaks index contract `8.0.0`. Move the index to contract
  8.0 with it or before it: an index at an older major refuses every call
  from this server, and this server reads its answers as unavailable, so
  `search_by_meaning` answers by keyword, the console can't reach the index,
  and the sync loop backs off until both speak major 8.
- A deployment that runs the sync copy (`syncCopy=true`) and turns on the
  index changes webhook reapplies its template, which creates
  `IndexCheckAsks` and gives the sync copy's storage identity Contributor on
  it ([docs/index-changes.md](docs/index-changes.md#settings)). Until then
  the sync copy reads the table as empty and `check` asks wait and alert.
  Set `MCP_INDEX_CHANGES_ENABLED=true` on the sync copy as well: it sends
  `check` asks only while its own setting is on, and turning the webhook off
  means turning it off on both copies.
- Settings backup needs its own storage account, which a deployment does not
  create, since deploys update the image and never apply Bicep. Until it
  exists the server runs as before with backup off, and the admin console says
  so. Deploy `infra/settings-backup.bicep` and set
  `SETTINGS_BACKUP_BLOB_ENDPOINT`, `SETTINGS_BACKUP_CONTAINER` and
  `SETTINGS_BACKUP_RETENTION_DAYS` on the Container App, then lock the
  retention policy ([runbook: settings
  backup](docs/operations-runbook.md#settings-backup)). New installs from
  `infra/main.bicep` or `infra/container-app.bicep` get it by default.
- A deployment running the sync copy gives it the same default deny settings
  as its answering app (`DEFAULT_MAIL_DENY_FOLDERS`,
  `DEFAULT_SHAREPOINT_DENY_PATHS`, `DEFAULT_BLOCKED_SENSITIVITY_LABELS`). The
  templates now do this; a deployment that changed them by hand on the
  answering app sets the same values on `<containerAppName>-sync`
  ([docs/sync-copy.md](docs/sync-copy.md#default-deny-entries)).
- A deployment that already runs the sync copy (`syncCopy=true`) reapplies
  its template with the three new parameters, `mcpIndexGrantClientId`,
  `mcpIndexGrantClientSecret` and `mcpIndexMailWindowDays`, before the sync
  copy's next image roll. The sync copy now refuses to start without the
  settings they write, and deploys update the image and never apply Bicep, so
  a deployment with `SYNC_COPY_APP_NAME` set that rolls first gets a sync copy
  revision that never becomes healthy. The template refuses to apply with
  `syncCopy` on and any of the three missing
  ([docs/sync-copy.md](docs/sync-copy.md#deploying-it)). A deployment without
  the sync copy has nothing to do.

### Added

- A `companionEvaluationSubnet` parameter on `infra/main.bicep` and
  `infra/container-app.bicep`, default off, for a short-lived evaluation
  machine only: a virtual machine that stands in for an index during an
  evaluation and is deleted at the end. On, with `zoneRedundant`, it adds one
  undelegated subnet, `companion-evaluation` (`10.40.6.32/27`), and a
  security group that lets in one port (`companionEvaluationPort`, default
  443) from this server's subnet and nothing else, and lets out HTTP and
  HTTPS to the internet and Azure DNS, with nothing in the network. The
  subnet id comes from a new module, `infra/evaluation-subnet.bicep`,
  deployed as `<appName>-evaluation-subnet` only with the option on. Off
  deploys and outputs exactly what the templates did before
  ([docs/zone-redundancy.md](docs/zone-redundancy.md#a-subnet-for-an-evaluation-machine)).
- While the index is still reading a site index into memory, after a
  restart, a failover or a new build, its `find` refuses a question that
  names a site with `sites_loading` (index contract 8.0.0).
  `search_by_meaning` then answers by keyword with the reason
  `sites_loading` and a note asking the person to ask again in a minute or
  two, naming no site. The console's site list shows such a site as "index
  loading" beside its age, from the `indexLoading` the index puts on a
  site's report on `status` for an administrator. A `status` answer carrying
  `indexLoading` on a mailbox, or as anything but `true`, is read as
  unavailable ([docs/search-by-meaning.md](docs/search-by-meaning.md#when-the-answer-is-by-keyword)).
- `eval_search`, off by default behind `EVAL_SEARCH_ENABLED`, for a
  short-lived evaluation of a search index only. It runs the
  `search_by_meaning` path with no keyword search, tags on or off per
  question with `useTags`, and an empty answer with `noAnswerReason` when the
  index can't help. It is offered only to an agent key a Global
  Administrator marks for the evaluation's participant (**Admin → Agent
  Keys**, `PATCH /api/manage/agent-keys` with `{ evalParticipant }`). The
  index is asked with this server's managed identity; the key never leaves
  this server ([docs/eval-search.md](docs/eval-search.md)).
- A chosen site's file writes carry the text of the library columns an
  administrator names for tags in `INDEX_SYNC_TAG_COLUMNS` (internal column
  names, separated by commas, at most 20), so a file is tagged by a client or
  deal its library records and its text never names. The batch read takes them
  from the file's list item after every control has passed, only for a file
  sent with text, and never for mail. Unset, nothing is read. The sync copy
  refuses to start on a name that isn't an internal column name
  ([docs/index-sync.md](docs/index-sync.md#a-chosen-sites-work)).
- The templates set the index addresses. `searchByMeaningIndexUrl` and
  `searchByMeaningIndexAudience` set `SEARCH_BY_MEANING_INDEX_URL` and
  `SEARCH_BY_MEANING_INDEX_AUDIENCE` on the answering app, and, with
  `syncCopy`, `mcpIndexWriterUrl` and `mcpIndexWriterAudience` set the sync
  loop's `MCP_INDEX_WRITER_URL` and `MCP_INDEX_WRITER_AUDIENCE`, with
  `MCP_INDEX_WRITER_IDENTITY_CLIENT_ID` set to the sync copy's own identity.
  Each pair is set only when given, so a template applied without them
  deploys what it did before. The deployment refuses a URL that isn't
  `https`, carries user info, a query or a fragment, has a malformed host
  or port, gives one without the other, or names an address outside the
  private ranges
  (`infra/index-address.bicep`). A deployment that set these by hand on the
  Container App passes them as parameters the next time it applies its
  template; otherwise that apply removes them.
- `search_by_meaning` shows the caller's own mailbox's coverage and
  first-pass state beside its age, as the index's `find` reports them under
  contract 7.0.0, in `index.mailbox`, and names any searched partition whose
  last success is more than three hours old as stale, with a note. Each site
  asked about gets its age and nothing else in `index.sites`: whether it was
  searched, its last success to the hour, and whether it is stale. Nothing
  is fetched from `status` for an answer. A `find` answer whose mailbox
  report lacks either field, or whose site report carries one, is read as
  unavailable
  ([docs/search-by-meaning.md](docs/search-by-meaning.md)).

- The sync loop reads chosen sites ([docs/index-sync.md](docs/index-sync.md#a-chosen-sites-work)),
  only in the sync copy and only with `MCP_SITE_INDEX_ENABLED=true` there as
  well as the loop's own settings. A site's work opens the site in a sync
  cycle, which runs the tripwire and the permission alert checks, under the
  opt-in number on its chosen row, checked again before every operation so a
  renewal refuses the stale work's next read, sends the site's drives as the source list
  and their files as clean chunks, and names chosen sites whose lifetime ran
  out with the ended grants. Every worker shares one cycle; one that can't
  start is tried again after five minutes. A site's presence check stays due,
  and its writes carry no tag entries or library columns yet.

- The index changes webhook ([docs/index-changes.md](docs/index-changes.md)),
  off unless `MCP_INDEX_GRANTS_ENABLED=true` and
  `MCP_INDEX_CHANGES_ENABLED=true`. Another system the firm runs, such as an
  offboarding script or a relabeling job, calls `POST /api/index/changes`
  with a request id and `check`, `rebuild` or `stop` for mailboxes, sites or,
  for `check`, items. An administrator issues each system its own credential
  in the console, limited to named actions, to any person's mailbox or named
  people, and to named sites, and never the whole firm: an Entra workload's
  app-only token, or requests signed with HMAC-SHA256 under a secret that
  expires. An Entra identity holds one live credential, enforced by a
  reservation row written in the same transaction as the credential, so two
  administrators issuing for it at once get one credential, not two. Once an
  identity has a reservation, only its live holder authenticates; a revoked
  holder refuses the identity. Issuing Entra credentials is off until the
  operator sets `MCP_INDEX_CHANGES_ENTRA_ISSUE=true` after confirming no older
  revision is running. A replayed signed request, an expired secret, and a target or
  action outside the credential are refused. Rebuild and stop go through the
  console's clear path and succeed only once the index has written the entry;
  otherwise they answer an error and the request waits, held, and is retried.
  Webhook rebuilds are capped at one an hour and three in 24 hours per
  partition: calls inside the hour join one later slot and hold the target,
  and a fourth answers `rebuild_cap` until an administrator's console rebuild
  releases it. `check` is passed to the sync copy, which sends it to the
  index as `check_now`; a `check` is `queued` or `sent` only once every ask
  it was split into is kept, and answers `not_queued_yet` until then.
  Unusual volume, a capped partition and an ask the
  sync copy hasn't sent each alert. `GET /api/index/changes/{changeId}` looks
  a call up. Both routes share a per-address limit,
  `RATE_LIMIT_INDEX_CHANGES_PER_MINUTE` (60 by default); a request that
  proves no credential writes no audit row; and concurrent calls share one
  fetch of Entra's key set. With either setting off, the routes answer 404 and
  the tool list is unchanged.
- The sync loop sends other systems' asks to check items now as `check_now`
  before it asks what is due, only for a partition it holds a live grant for
  and only while `MCP_INDEX_CHANGES_ENABLED` is on in the sync copy
  ([docs/index-sync.md](docs/index-sync.md#checking-now)). Each ask is
  claimed by one sender across every worker and replica, sent once and
  settled only by that sender; a claim left by a sender that died is taken
  over after five minutes.

- The index sync loop ([docs/index-sync.md](docs/index-sync.md)), off unless
  `MCP_INDEX_SYNC_LOOP_ENABLED=true`, and only ever in the sync-only copy. It
  asks an outside index's writer what is due, opens the person's index grant
  only when it carries the opt-in number the index named, sends the whole list
  of folders it walks after policy (a folder page Graph answers malformed
  refuses the whole list, rather than leave a folder off it, and so does a next link that is present but null, that leads anywhere but the listing being paged, or that carries no paging position that starts exactly after the folders already read), answers the index's check pass, and sends
  each changed folder as clean chunks with its cursor and the tag list
  version. It calls the writer with the sync copy's own managed identity at a
  private address only: the image refuses to start when the writer's address
  is public, and every connection refuses a public DNS answer. A folder is
  walked from the start at most once an hour and three times in 24 hours,
  then held until an operator releases it. When the index says it is busy or
  can't answer, on any call, the loop backs off before its next call, never
  sooner than a wait the index names and never longer than 15 minutes.
  Stopping the loop ends a work at its next step, a wait inside it included. A pinned pass over a mailbox too
  large for one hold carries on in the next work from the cursors the index
  stored during the pass, so each folder is walked from the start once a
  pass. At most two Graph requests per
  mailbox are in flight across replicas, now including the lookups that open
  a grant, the folder list, batch read and batch check, and opening a grant
  counts as one operation against the day's cap. A folder list whose next
  link is unusable or repeats is refused whole, and each of its pages is
  requested only after the loop checks its hold and stop. A grant checks its
  stop record and its row again before every Graph request it sends, not only
  before each operation, so a stop made on this server part way through a
  paged folder list or a batch read ends it before its next request. A
  session opened before the person renewed is refused without ending the
  renewed grant. A firm-wide switch in the new `IndexSyncControl` table
  stops it at its next step. The sync copy can only read that table, so it
  can't clear its own stop; the full-resync counts it writes are in a
  separate `IndexSyncResyncCap` table. The templates create both with
  `syncCopy` on. Every step of the folder list stops by the end of the
  index's hold, and a wait the index names is only taken if it ends before
  the hold does. Mailbox writes carry no tag entries. Shared sites aren't read. With the
  setting off nothing changes.
- The index sync loop answers the index's weekly presence check: when a work
  is due one, it sends up to 20 items that changed between an hour and 30
  days ago, were received inside the grant's mail window, that policy allows
  and that have text, as `presence` under the work's lease. The listing never
  reads ids or times of mail received before the grant's window. A pick it couldn't make whole isn't sent, so the check stays
  due ([docs/index-sync.md](docs/index-sync.md#the-weekly-presence-check)).
- The index sync loop sends the policy revision as a `policy_revision` call
  before it asks what is due, whenever the revision has risen past the last
  one the index acknowledged from this process. A refused or unanswered call,
  or one answered with a lower revision, doesn't hold up the ask, since `due` carries the revision too, and is sent
  again before the next one. A stop or the switch turning off while that call
  is out means `due` isn't asked, and workers asking together send it once
  between them ([docs/index-sync.md](docs/index-sync.md#before-each-ask)).
- Tags for `search_by_meaning` ([docs/search-by-meaning-tags.md](docs/search-by-meaning-tags.md)),
  off unless `SEARCH_BY_MEANING_TAGS_ENABLED=true`. A firm keeps a SharePoint
  list of deal, client and subject names, each with a number
  (`SEARCH_BY_MEANING_TAG_LIST_SITE_ID`, `SEARCH_BY_MEANING_TAG_LIST_ID`). The
  list is read as the person asking, so only entries they can open are used.
  A name in a question moves tagged items up, and the new `tags` argument
  filters by name, with results marked `tagMatch`. A name the person can't
  open is reported exactly like one on no entry. Only numbers reach the index.
  The sync copy can read the whole list with its own identity and describe a
  version by keyed digests (`SEARCH_BY_MEANING_TAG_DIGEST_KEY`); sending it is
  not built yet. An agent key gets tags only when SharePoint and the list's
  site are open to it. With the setting off the tool list and behaviour are
  unchanged.
- `search_by_meaning` speaks index protocol `5.0.0`, the index's current
  major. `find` and `forget` keep the same fields; an index answering with
  another major is read as unavailable and the answer comes from keyword
  search.
- The search index console ([docs/index-console.md](docs/index-console.md)),
  off unless `MCP_INDEX_GRANTS_ENABLED=true`. A person opts their own mailbox
  in from the console, picks how long from 14, 30, 90, 180 or 365 days or
  always (starting on 90), opts out, and clears it. An administrator picks
  shared sites from the allow-list for a length from the same menu, after
  being told that everything in the site will be indexed, and can clear any
  person, any site or the whole firm. Each clear asks whether to rebuild or
  stop, and shows the count before, the count after and when the last backup
  holding the data expires. A clear counts only once the index has recorded
  it: until then the console says "not cleared yet", the target is neither
  searched nor synced, the request is sent again every minute, and the
  operator is alerted after five tries. An opt-in carries the newest record
  number the index had applied when its screen was shown, is held while a
  clear covering it waits, and is never sent again after a refusal for good.
  The console shows age, coverage and errors for each mailbox and site, and a
  calendar reminder goes on the person's calendar 14 days before the end for
  90 days or more, 7 for 30 and 3 for 14. An administrator can suspend the
  sync copy, keeping every grant, or end every grant and site at once.
  Turning the setting off ends every grant and chosen site on this side, and
  turning it back on brings none back. With the setting off, the routes
  answer 404 and the tool list is unchanged; a deployment that never turned
  it on has nothing written.
- Chosen sites for an outside retrieval index
  ([docs/index-sites.md](docs/index-sites.md)), off unless
  `MCP_SITE_INDEX_ENABLED=true`. An administrator picks shared sites from the
  allow-list in the search index console, confirming that everything in each
  will be indexed, and the sync-only copy reads the console's own chosen list
  and nothing else to decide which sites it may read, so a site cleared and
  stopped there, alone or with the firm, is not read again. It reads their files, change feed and labels
  with its own managed identity under Graph's `Sites.Selected`, through a
  client that reads only the picked site's own drives and never writes. Before
  every sync cycle it checks that both permission alert rules exist, are two
  different rules each reading its own audit log, are on, name the identity
  and have fired in the last 30 days, then tries a set-aside
  site, mailbox and OneDrive; if any opens it stops every read and records the
  trip until an administrator clears it. While any label is blocked, it reads
  a known label back from a Word file and a PDF first, and an empty answer
  refuses every shared site; a cycle that started with no label blocked
  refuses every read once one is, until a new cycle proves support. An audit
  row naming the site is written before every Graph read of a chosen site or the proof site, the drive list and each
  proof file included, and a row that can't be written refuses the read.
  A picked site's drive list is followed through every Graph page, and a list
  that can't be proved complete refuses the site.
  `scripts/site-identity.js` grants and removes one
  site with an administrator's own sign-in and audits every Graph permission,
  site grant and Exchange assignment the identity holds against the picked
  sites ([docs/site-identity-script.md](docs/site-identity-script.md)), failing
  rather than passing on a Graph list it couldn't read through to its last page. With
  it off the routes, the tool list and the templates' output are unchanged.
  The README and [what an agent can never do](docs/what-an-agent-can-never-do.md)
  now state the application permission a deployment has when it is on.
- An internal change feed for the server's own index sync
  ([docs/index-change-feed.md](docs/index-change-feed.md)), off unless
  `MCP_CHANGE_FEED_ENABLED=true`. It reports what changed in one mail folder
  or one SharePoint drive as an index grant's owner, one Graph delta page at a
  time, with every rule the live read tools apply checked before an id leaves
  and a newly refused item reported as removed. Mail ids are immutable ids.
  Cursors are opaque handles bound to the grant and the source, stored
  encrypted in `IndexChangeCursors`, valid until 8 days after their successor
  is used, and the Graph link behind each is checked for host and path before
  it is followed. A policy revision number in `IndexPolicyRevision` rises
  after every settings write that can narrow access. At most two Graph
  requests per grant are in flight across every replica: page reads for a
  grant in one process share two slots, and a lease per grant in
  `IndexGrantLeases` lets one process read a grant at a time, refusing another
  as `grant-busy`. It adds no tool and no route, and with the setting off
  nothing changes.

- The two-person access test for `search_by_meaning`
  ([docs/search-by-meaning-access-test.md](docs/search-by-meaning-access-test.md)).
  On every change, two people with different access ask through the endpoint
  against a fake Graph that enforces it; any trace of an item the asker can't
  open in an answer, error, count, citation or log line fails the build, and
  CI checks that the test fails against a server with the live read removed,
  with the wrong person's sign-in, or with a refused item counted
  (`npm run check:access-mutations`). `scripts/access-check.js` runs the same
  cases against a real tenant before a firm relies on the tool; it passes only
  on answers that came through the meaning index, with each hidden item shown
  to be in the index, and refuses a plan whose cases don't hide an item from
  one of the two people. It sends both people's agent keys only to an
  `https://` URL, refusing any other before a request, and follows no
  redirect. Nothing in the server changes.
- `search_by_meaning`, off by default (`SEARCH_BY_MEANING_ENABLED`); with the
  setting off the tool list and every behaviour are unchanged
  ([docs/search-by-meaning.md](docs/search-by-meaning.md)). It finds the
  caller's own mail and the SharePoint files they can open by meaning,
  through a chosen backend (`SEARCH_BY_MEANING_BACKEND`: an outside index over
  HTTPS with the app's managed identity, or a not-yet-built Work IQ slot),
  blended with keyword search. The places to search are built from the
  session, never from the caller. Every hit is read again live as the caller
  in the same call before it is returned, with the deny-list, allow-list, key
  narrowing and label gate applied; a refused hit is never mentioned or
  counted, and each refusal has a reason code that decides whether the index
  is told to forget the item. When the backend is down, over a limit, busy or
  slow, the answer is the keyword answer with the reason. Each person may ask
  30 questions in ten minutes and 300 a day, counted in a new
  `meaningQuestionCounts` table.
- Batch read and batch check for an outside retrieval index's sync, off by
  default (`INDEX_SYNC_ENABLED`) and not yet called by anything
  ([docs/index-batch.md](docs/index-batch.md)). The read returns up to 20
  messages or site files as clean text cut into numbered chunks, the same way
  every time, with mail's quoted replies, signatures and footers removed. The
  check says `allowed`, `removed` or `try_again` for each and returns no
  content. Both apply the service switches, the site allow-list, the deny-list
  and blocked labels before reading anything, and a label that can't be read
  is `try_again`, never allowed. A batch read is bounded in what it holds: an
  oversized item comes back with no chunks and `tooLarge`, and a batch past
  2,000,000 characters of chunks answers the rest `try_again` (`batch_full`).
  Neither is a tool or a route. Audit rows gain the source `sync`.

- A sync-only copy, off by default ([docs/sync-copy.md](docs/sync-copy.md)).
  `MCP_RUN_MODE=sync` runs the image with `GET /health` as its only route: no
  MCP endpoint, tools, REST routes, console or sign-in, and no application
  keys needed. An unknown `MCP_RUN_MODE` stops the container at startup. The
  templates' new `syncCopy` parameter deploys it as a second Container App
  with no ingress and a managed identity of its own, and the
  optional `SYNC_COPY_APP_NAME` deploy variable rolls it forward with each
  deploy. A new CI check, `scripts/sync-identity-check.js`, fails if the
  answering app is given that identity or any Graph application permission,
  including by renaming one of the answering app's own identities to it or
  through a nested module. It reads every template under `infra/` and fails
  on any module, nested deployment, import or Bicep extension whose source it
  cannot read. It also checks the templates as Bicep evaluates them: two new
  snapshots under `infra/snapshots/` with `syncCopy` on must equal the
  defaults plus the sync app and its identity, and that identity's id must
  appear in no other resource.
  With the option off, routes, tools and template output are unchanged. The
  Functions worker's entry point is now `dist/startup/main.js`, which loads
  the same function files the old glob did.
  The sync copy also gets a second identity, `<appName>-sync-storage`, for
  Table Storage and the grant key, so the Graph identity holds no Azure role.
  Its roles are on single tables listed in `infra/sync-tables.json`, read
  where the copy only reads and read-write where it writes, never on the
  account and never on the session, MSAL cache or install nonce tables. The
  template creates those tables, and in sync mode the server opens no other
  table, sends no `createTable` and refuses the account-wide table client.
  `MCP_INDEX_GRANT_KEY` reaches the sync copy as its one secret, a Key Vault
  reference to a secret only the storage identity may read, from the
  templates' new `mcpIndexGrantKey` parameter, which `syncCopy` requires. The
  deployment refuses a value that isn't 64 hex characters, or that decodes to
  either session store key, comparing keys as the code reads them (trimmed,
  either case; `infra/key-checks.bicep`). The sync copy refuses to start
  without a usable grant key, so it never becomes ready unable to open a
  grant. The template check and its snapshots hold all of it.
  The templates also give the sync copy the rest of what opening a grant
  needs: `AZURE_TENANT_ID`, the grant registration's `MCP_INDEX_GRANT_CLIENT_ID`
  and `MCP_INDEX_GRANT_CLIENT_SECRET`, and `MCP_INDEX_MAIL_WINDOW_DAYS`, from
  the new `mcpIndexGrantClientId`, `mcpIndexGrantClientSecret` and
  `mcpIndexMailWindowDays` parameters, which `syncCopy` requires, plus an
  optional `mcpIndexGrantDailyOperations`. The client secret is a second Key
  Vault secret only the storage identity may read. The deployment refuses a
  missing client id or secret, a window outside 1 to 3650 days, and a grant
  client id equal to `azureClientId`, and the sync copy refuses to start
  without any of them.
- Automatic settings backup with point-in-time restore
  ([docs/settings-backup.md](docs/settings-backup.md)). After every settings
  change, at startup and hourly, the server writes a full JSON snapshot of the
  deny lists, `serviceSettings`, per-user service overrides, mail settings,
  the draft-mode policy and the outbound policy, with a schema version and a
  checksum, to a separate Entra-only storage account that is versioned, under
  a retention policy (90 days by default) and delete-locked. A restore reads
  each snapshot as it was first written, even if something else has since
  written over its name. Sessions, the
  MSAL cache, install nonces and agent keys are never included, so a restore
  cannot bring back a revoked key or a signed-out session. A failed snapshot
  never blocks the change; it raises an alert and is retried. Each change's
  snapshot is written before the request that made it completes. Global
  Administrators see the last snapshot's age in the admin console, pick a
  time, preview the changes with anything that loosens access called out,
  and confirm. `node dist/cli/restoreSettings.js` does the same for a fresh
  install or when the console is down. Each restore snapshots the current
  state first, is audited, and finishes when run again if it stops part way;
  one stopped after some of its acknowledged loosening changes says how many
  landed, and counts a write that failed without a definite answer from
  storage as one that may have landed. Settings writes on every replica run one at a time under a shared
  lease that is held until the change's snapshot is stored, so each snapshot
  is exactly the state its change left. Startup, periodic, catch-up and
  manual snapshots hold the same lease while they read. Every holder renews
  it and checks it still holds it before acting on it, a settings write
  immediately before each change it makes, and each capture reads
  the settings twice and keeps only a read that did not change under it. A
  restore holds the same lease, writes
  each row only if it is unchanged since it was read, and stops rather than
  overwrite a change that lands while it runs. A settings write refused
  because a restore is running answers `409 Conflict` with a `Retry-After`.
  A second alert fires when no snapshot has been stored for three hours,
  read from the snapshot account's own write log rather than from the app,
  so it catches an app that writes nothing at all, including one that has
  never written a snapshot, and it clears on its own when snapshots resume.
- A `zoneRedundant` parameter on `infra/main.bicep` and
  `infra/container-app.bicep`, default off. On, it creates the Container Apps
  environment zone-redundant inside a new virtual network, with a `/23`
  infrastructure subnet and room left for a private database subnet, and runs
  at least two replicas. Off deploys exactly what the templates deployed
  before. `environmentName` and `containerAppName` parameters, defaulting to
  today's names, let an existing install build a second environment beside its
  first. [docs/zone-redundancy.md](docs/zone-redundancy.md) covers the option
  and the move, which keeps the storage account and keys so nobody signs in
  again, and its way back.
- A `companionSubnets` parameter on `infra/main.bicep` and
  `infra/container-app.bicep`, default off, for a companion service run beside
  this server in its virtual network. On, with `zoneRedundant`, it adds four
  subnets (one for the companion's own Container Apps environment, one
  delegated to PostgreSQL flexible server, one for private endpoints, one for
  the companion's backup-age check) and a security group on the first and the
  fourth. The companion's environment subnet is delegated to a workload
  profiles environment, whose platform dependencies fit the rules: in, HTTPS
  from this server's subnet only; out, the database and private endpoint
  subnets and the Azure platform services a container needs, Entra included,
  with no other internet and no route back to this server. The backup-age
  check's subnet, also delegated, has a security group of its own: nothing in
  but the platform's traffic; out, the companion registry's private endpoint
  and Azure Resource Manager on 443 and the same platform services, and
  nothing to the database, the companion's environment or this server. The
  registry endpoint is named through an application security group the
  companion's template puts it in. The security groups, that group and the
  subnet ids come from a new module, `infra/companion-subnets.bicep`, deployed
  only with the option on; the ids are its deployment's outputs. Off deploys
  and outputs exactly what the templates did before ([docs/zone-redundancy.md](docs/zone-redundancy.md#subnets-for-a-companion-service)).
- `infra/snapshots/`: the templates evaluated offline by `bicep snapshot` for
  each set of options, checked by a new CI job, Template Snapshots, so a
  change in what a template deploys shows in the diff.
- `scripts/work-iq-probe.js`, run by hand and never by the server: it calls
  Microsoft Work IQ's `retrieve` for mail, tries each result field as a Graph
  message id through `read_message` with a read-only agent key of the same
  person, and prints how many mapped, the latency, and any cost the API shows.
  It prints numbers only and stops at 100 calls. A replay fixture runs it with
  no tenant. See [docs/work-iq-probe.md](docs/work-iq-probe.md). No tool,
  route or setting changes.
- A `minReplicas` parameter on `infra/main.bicep` and
  `infra/container-app.bicep`, default 1, so a deployment can keep a second
  replica running and a crash no longer cuts every user off until a
  replacement starts. An existing install sets it with `az containerapp update
  --min-replicas 2`; deploys leave it alone. Cost, and what two replicas do to
  the per-address rate limits, are in the operations runbook (Scaling). A local
  check, `dev/two-replica-check.js` (`npm run check:two-replica`), runs
  sign-in, device-code sign-in, logout and agent-key revocation across two
  replicas and kills one under load. CI runs it on every change against
  Azurite, now a pinned devDependency.
- A release process: `vX.Y.Z` tags, this changelog, and
  `scripts/release-check.sh`, which CI runs on every pull request and the
  release workflow runs against the tag before it builds anything
  ([docs/releasing.md](docs/releasing.md)).
- Issue forms for bug reports, feature or control requests, and deployment
  questions.
- [docs/claude-cowork.md](docs/claude-cowork.md): connecting Claude Cowork
  through the desktop extension, why a session cannot install it and a
  claude.ai custom connector does not work, and a CLAUDE.md block that makes
  this server the source of truth.
- [docs/deployment-pattern.md](docs/deployment-pattern.md): the options for
  running an instance that stays current with this repository without a fork
  that drifts.
- `create_event` and `update_event` take `isReminderOn` and
  `reminderMinutesBeforeStart`, so an event can be written with its reminder
  off or at a chosen lead time instead of always getting the mailbox default.
  The lead time accepts any whole number from 0 to 2147483647, Graph's Int32
  range, not only the two weeks Outlook's picker offers.
  `get_event` returns both. The REST routes under `/api/calendar/events` accept
  and return the same fields.
- Sensitivity label blocking. An administrator lists Purview label ids
  (admin console, Global Deny List > Blocked Sensitivity Labels, or deny-list
  type `label`; `DEFAULT_BLOCKED_SENSITIVITY_LABELS` for a deployment default),
  and any OneDrive or SharePoint file, message, attachment or event carrying one
  is refused before its content, preview, search hit or reply draft is returned,
  and dropped from file, event and attachment listings. Office files are checked
  in both Open XML and legacy binary formats, and PDF labels are read from
  compressed metadata too.
  Users and agent keys can add labels but not remove the administrator's. It
  fails closed when a label can't be read, and every refusal is audited with the
  label id. `move_event` refuses a blocked event, because its copy would
  carry no label. Off until a label is listed, and then it costs one Graph call per
  checked item ([docs/sensitivity-labels.md](docs/sensitivity-labels.md)).
- Mail attachments take `contentId` and `isInline`, so an image can be
  embedded in an HTML body as `<img src="cid:...">` instead of arriving as an
  attachment and a broken image. That is how a signature logo travels, since
  Graph neither adds nor exposes the user's Outlook signature. It works on
  `create_draft`, `send_mail` and the matching REST routes, from any attachment
  source. An inline image on a text body is refused with the `bodyType` to set
  ([docs/mail-signatures.md](docs/mail-signatures.md)).
- `update_message` and `PATCH /api/mail/messages/{id}` take `attachments`,
  added alongside the draft's existing ones. With no body in the call the
  draft's body is untouched, so a logo can be added to a draft from
  `reply_to_message` or `forward_message`. The stdio shim (1.2.0) resolves
  local `path` attachments on `update_message` too.
- `search_mail` and `GET /api/mail/search` take `match`: `phrase` (the default, the
  old behaviour), `all` (every word in `q`, in any order) or `any` (at least one
  word). Each word is quoted on its own, so none can act as KQL. The folder
  `$filter` and the folder scan apply the same mode, and the response reports
  the `match` that ran whenever `q` was given.

- `read_file`, `read_onedrive_file` and `get_attachments` (with
  `attachmentId`) take `format: "text"`, which returns readable text from a
  Word (.docx), PowerPoint (.pptx), Excel (.xlsx) or PDF file instead of its
  bytes as base64. It runs only after the sensitivity label check has released
  the file. The parser runs in a short-lived child process with no environment,
  read access only to its own code and pdf.js, and size, time, memory and
  output limits (`TEXT_EXTRACT_*`, see the README); a file it can't read, or
  one past a limit, is refused with a message saying how to get the raw bytes.
  Without `format`, or with `format: "raw"`, the tools return what they did
  before. [docs/threat-model.md](docs/threat-model.md) section 12 covers the
  new surface. Adds the `pdfjs-dist` dependency.

- Index grants ([docs/index-grants.md](docs/index-grants.md)), off unless
  `MCP_INDEX_GRANTS_ENABLED=true`. A person who opts in lets the sync-only
  copy read their mail for a retrieval index, through a separate app
  registration that carries delegated `Mail.Read` and nothing else
  (`MCP_INDEX_GRANT_CLIENT_ID`, `MCP_INDEX_GRANT_CLIENT_SECRET`,
  `MCP_INDEX_GRANT_REDIRECT_URI`). The refresh token is kept in `IndexGrants`
  under a key of its own (`MCP_INDEX_GRANT_KEY`), never a session store key. A
  grant has no bearer, route or tool: only the sync copy's own loop opens one,
  in a process that holds neither session store key, and every read goes
  through a Graph client that sends only GET requests for the owner's own mail.
  Junk Email, Deleted Items, Drafts and mail older than
  `MCP_INDEX_MAIL_WINDOW_DAYS` are never read. The person picks 14, 30, 90, 180
  or 365 days or always; only they can renew, and use never extends it. A grant
  ends on opt-out, sign-out everywhere (logout ends it before the sessions),
  Entra refusing its token, expiry, a stop the index reports, a mismatched
  opt-in number, 14 days without a sync, or a token carrying more than
  `Mail.Read`. An append-only stop record (`IndexGrantStops`) is checked before
  every read, so a restored grant row stays refused. Reads fail closed on the
  stop record, on their audit row and on a per-person daily cap
  (`MCP_INDEX_GRANT_DAILY_OPERATIONS`, `IndexGrantUsage`). The console page and
  the sync loop that use grants are not part of this release. With the setting
  off, behaviour, routes and the tool list are unchanged, every grant function
  refuses before it reaches storage or Entra, and the image refuses to start as
  the sync copy. Renewing a grant takes a fresh consent from the person, so the
  answering copy never decrypts a stored grant.
- The sync app's template sets `MCP_INDEX_GRANTS_ENABLED=true`, because the
  image no longer starts in sync mode without it.
- The sync identity check now fails if the sync app's template or snapshot
  names `MCP_DATA_ENCRYPTION_KEY` or `MCP_SESSION_HMAC_KEY`.
- `read_message` takes an optional `includeHeaders`. Set to true, the result
  gains `internetMessageHeaders`: every header name and value Graph holds for
  the message, in order, including the `Received` chain and any header the
  sending tool added. Headers are read only after the deny list and label gate
  pass, and need no scope the tool did not already use. The REST route takes
  the same option as `?includeHeaders=true`. Without it the output is
  unchanged.

### Changed

- CI, the IaC scan and the release build read their runner from the Actions
  variable `CI_RUNNER`, so a deployment fork can run them on its own runners
  instead of spending metered minutes on every sync. CI's Test and Container
  Boot jobs stay on `ubuntu-latest`: they need `python3` and `pwsh`. Unset,
  nothing changes,
  and a pull request from a fork always runs on `ubuntu-latest`
  ([docs/deployment-pattern.md](docs/deployment-pattern.md#how-deployments-track-upstream-today)).
- `read_message`, `get_attachments`, their REST routes, the
  `search_by_meaning` live read and the index batch read ask Graph for
  immutable message ids, so each takes the immutable id an index holds and
  finds the message after it moves folder, with the deny-list and label check
  applied to the folder it is in now. A default id still works.
  `read_message` and `search_by_meaning` now report a message's immutable id,
  and `search_by_meaning`'s keyword search asks for immutable ids too, so a
  message found by both the index and keyword search is one result where it
  was two ([immutable message ids](docs/index-change-feed.md#immutable-message-ids)).
- The sync loop never follows a cursor the change feed didn't issue for that
  grant and that folder or drive, and no longer walks the source from the
  start in its place: the source is left for that step and nothing is written
  for it. A cursor that is dead still walks the source again. The feed's
  handles now carry a tag keyed under the grant key, so a handle it issued
  whose row has since been deleted is refused as expired, not invalid. A
  handle issued before this release whose row is gone stays invalid, and its
  source waits for the index's next walk from the start
  ([docs/index-change-feed.md](docs/index-change-feed.md#cursors)).

- The sync loop's mailbox writes carry the whole tag list for name matching,
  where they carried no entries, so mail is tagged by name. The index stores
  only entry numbers, and a question can filter only by entries the asker can
  open; its database does record that a person's mail mentions a name whose
  entry they can't open ([docs/index-sync.md](docs/index-sync.md#tags)). After
  a stale refusal the loop reads the list again rather than resending the one
  read at the start of the work. A walk pinned to a version tags with the list
  kept for that version, and tells the index with `pinned_list_lost` when it no
  longer holds it and the list reads as another version.

- Index contract `6.1.1` (`INDEX_PROTOCOL_VERSION`), for `find`, `forget`,
  the console's calls and the sync loop. The index's contract kit is copied
  unedited into `src/contract/` and a test holds the copy and the version to
  its manifest. The sync loop takes a list to check of up to 200 items and
  answers it in `check_results` calls of at most 20, in order, under the
  work's lease, sending nothing more of it after a refusal. A source list
  part the index couldn't commit is sent again once, not twice, as the
  contract says. The kit's m365-mcp conformance cases run against the sync
  loop, and the ones this build doesn't pass yet are listed with the reason
  ([docs/index-sync.md](docs/index-sync.md#the-contract)).
- The change feed's cursors are encrypted under `MCP_INDEX_GRANT_KEY` instead
  of the session store's data key, so the sync copy that runs the feed needs
  no session store key. The feed has no caller yet, so no stored cursor is
  affected. The change feed and the batch read take a grant's own bounds (its
  window and excluded folders) when a grant hands them over.
- Built with TypeScript 6.0 instead of 5.9. The server compiles with
  `module` and `moduleResolution` set to `nodenext`, since TypeScript 6
  deprecates the `node10` resolution it used and 7 removes it. The output is
  still CommonJS and is the same apart from one lazy `import()` in
  `policyEnforcement`, which now stays a real dynamic import instead of being
  rewritten to `require`. Every tsconfig and the Jest transform name their
  `types`, which TypeScript 6 no longer picks up on its own. TypeScript 7 waits
  for the tools that load the compiler: `typescript-eslint` 8.77 accepts
  TypeScript below 6.1 and `ts-jest` 29.4 below 7, and 7.x ships no JavaScript
  compiler API for them or for the `ts.transpileModule` calls in
  `src/__tests__/fixtures/textExtractionChild.ts` and
  `dev/two-replica-check.js`.

### Fixed

- A settings restore took a refusal from storage on one of its writes (409,
  412 or 404) as proof the write had not landed. The storage client resends
  a request whose response was lost, and when the first attempt committed the
  resend is refused, so a loosening change could land while the console and
  the restore command said settings were no looser than before, and no change
  snapshot was taken. On a refusal the restore now reads the row back: a row
  already as the restore meant to write it counts as written, and a row it
  cannot read leaves the write uncertain.
- `read_file` and `read_onedrive_file` decoded every file typed
  `application/vnd.ms-excel` as UTF-8, because Windows uses that type for CSV
  files. A real legacy `.xls` carries the same type and is binary, so its bytes
  came back replaced with U+FFFD. A text-typed file that is not valid UTF-8 now
  comes back as base64, as mail attachments already did.
- A resume made in the same millisecond as a suspend lost to it about half
  the time, leaving the sync copy suspended, because the stop record ordered
  the two rows by their random key tail. A row written in the same
  millisecond as the newest one is now keyed one millisecond after it, so the
  resume wins.

### Security

- The administrator's Suspend stopped only mailbox reads: the sync copy kept
  reading chosen sites while syncing was suspended, though the console and
  threat model row 19.6 said Suspend stops every read. A site sync cycle no
  longer starts, and a site open and every operation on an open site refuse
  as `suspended`, while the sync copy is suspended or its newest switch row
  can't be read. The chosen rows are kept, and reads resume after Resume.
- A crafted legacy Office file (`.doc`, `.xls`, `.ppt`) could take the label
  check to well over a gigabyte: its DIFAT could list the same FAT sector
  thousands of times, and the reader copied it once per listing. A 10 MB file
  reached 1.3 GB, past the 1 GiB a replica runs in. The reader now refuses a
  DIFAT that lists a FAT sector twice or lists more than the file's size can
  need, refuses a sector chain that comes back on itself, and reads the mini
  stream and its FAT in place rather than copying them, so a file at the full
  read size is checked in a few megabytes. A refused file is unreadable, so a
  read is still refused while a label is blocked.
- With a sensitivity label blocked, `list_sharepoint_list_items` and
  `GET /api/sharepoint/lists/items` returned a document library's rows with no
  label check, and a row's fields carry its file's name. A library row whose
  file label is blocked or can't be read is now dropped and audited, as a
  folder listing drops the file. Folder rows and plain list rows are kept. One
  extra call per request tells a library from a plain list, and each file row
  costs one label lookup. When the list's kind can't be told, every row is
  dropped. With no label blocked, nothing changes.
- The tag list read for `search_by_meaning` is bounded in size. An entry's
  `OtherNames` over 8,192 characters or 50 different names is malformed, a
  read that keeps more than 4,000,000 characters across the list is too long
  and stops without fetching more pages, and the list is read 200 entries a
  page instead of 999. The sync copy logs which limit an unreadable list
  passed ([docs/search-by-meaning-tags.md](docs/search-by-meaning-tags.md#the-list)).
- The sync copy kept reading a chosen site while a rebuild of that site, or a
  firm-wide clear, waited for the index to record it, because only mailbox
  reads checked the holds in the stop record. A site open, every operation on
  an open site and the label proof's reads now refuse as `held` while a hold
  covering the site or the firm is open, or a hold row can't be read, and
  refuse as `record-unavailable` while the holds can't be read at all.
- The sync copy deployed by `infra/main.bicep` carried none of the answering
  app's default deny entries, so the change feed, which reads through index
  grants in the sync copy, applied no defaults: a mail folder the answering app
  denies by default (`Finance`, `HR`, `Legal`, `IR`, `Management`) was readable
  through a grant. Each template now passes both apps one `defaultDenyEnv`
  value, and `syncCopyDefaultsInvariant.test.ts` holds the two equal in the
  evaluated templates. The policy revision's defaults digest is now the same in
  both copies, so an answering-copy restart no longer draws a second raise from
  the sync copy.
- Search hits and the index's checks no longer take an empty answer from
  Microsoft's label lookup on its own. `extractSensitivityLabels` can answer
  with no label for hours after a file is labelled, so with a label blocked a
  file whose own bytes carried it could come back from `search_sharepoint` and
  `GET /api/sharepoint/search`, summary included, and be confirmed by the
  index's check. A hit Microsoft reports no label for is now judged by the
  label inside the file, read up to the inspection bound, and dropped when that
  can't be read. The index's check does the same unless the index passes back
  the `labelCheck` token from the read that last judged the file, and the file
  and the blocked-label list are unchanged since. Folder listings still take
  the lookup's answer: a file's name can appear in one while Microsoft hasn't
  registered its label
  ([sensitivity labels](docs/sensitivity-labels.md#a-label-microsoft-hasnt-registered-yet)).
  With no label blocked nothing changes.
- Lost settings no longer lift every restriction. A settings table that is
  deleted, emptied or recreated read exactly like a new install: empty deny
  lists, no read-only services, outbound policy `allow`, draft mode not
  enforced. Each tenant now has a marker in its own table (`DeploymentMarker`)
  and a row in each settings table that is always there once the marker is. If
  the marker is there and a row is not, every Microsoft 365 call for the tenant
  is refused with the reason, a `[settings-integrity] ALERT` line is logged,
  and the admin console lists what is missing. The console keeps working, so an
  administrator restores the settings and then confirms them
  (`POST /api/manage/settings-integrity`), which writes back anything still
  missing at its default. A new install and an existing install upgrading get
  their marker on first use with nothing to do, and clearing a list from the
  console is not affected
  ([operations runbook](docs/operations-runbook.md#issue-every-call-is-refused-with-this-deployments-settings-are-missing-from-storage)).
- Sensitivity label blocking no longer decides by file extension alone. A
  labelled document renamed to an extension that carries no label (for example
  `move_onedrive_item` with `newName: "report.zip"`), or attached to mail as
  `.bin` or with no extension, was returned without a label check. Graph is now
  asked for every drive file's label, and bytes in hand are judged by their
  content (compound file, Open XML package, PDF) whatever the name, on MCP and
  REST, in reads, listings, attachments and drive files attached to mail. It
  costs one more Graph call per file that isn't an Office or PDF type, and an
  attachment list now fetches every file attachment. In a listing or search
  hit, a file Graph can't label is judged by its content, read up to a 32 MiB
  inspection bound (or `MAX_READ_FILE_BYTES` when lower), and a file that can't
  be addressed is dropped whatever its name. An attachment list reads each
  attachment's raw bytes within the same bound, refusing one listed over it
  before fetching it. A PDF is recognised by `%PDF` anywhere in its first
  kilobyte, as PDF readers do, so a preamble ahead of the header doesn't hide
  its label.
- A blocked event's or message's subject is no longer echoed back by a write.
  `move_message`, `update_message` and `update_event` (and their REST routes)
  read the item's label after the write and leave `subject` out of the response
  when it is blocked or can't be read; the write itself still happens.
  `get_schedule` returns no subjects at all while a label is blocked, and says
  so in `subjectsWithheld`, because a free/busy block carries no id or label to
  check. One more Graph call per move or update while a label is blocked.
- Cleared the open npm advisories: `cross-spawn` 7.1.2, `hono` 4.13.23,
  `@hono/node-server` 2.1.11 and `fast-xml-parser` 5.12.1 in the lockfile, and
  overrides that lift `glob` to 14.0.7, `minimatch` to 11.0.10 and
  `@opentelemetry/instrumentation-http` to 0.223.2 past ranges their parents
  pin. `npm audit` reports nothing.

[Unreleased]: https://github.com/standardgauge/m365-mcp/commits/main
