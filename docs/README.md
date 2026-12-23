# Documentation

Reviewing this for a compliance or risk team? Start with
[what an agent can never do](what-an-agent-can-never-do.md), one page with the
controls, the gaps, and a mapping to HIPAA, SEC and FINRA requirements.

- [Customer go-live checklist](customer-go-live.md) — the ordered, tickable
  list a new tenant's deployment has to pass before its first user, with a
  check and a record entry per item
- [Threat model](threat-model.md) — assets, trust boundaries, threats with
  current mitigations and gaps, and penetration test scope
- [Threat review: index grants](index-grants-threat-review.md) — review of a
  proposal to run a second, non-answering copy of this server that fills a
  retrieval index from opted-in mail and chosen shared sites while their owners
  are away; not a pass, with the changes it needs
- [Index grants](index-grants.md) — off by default: a person's opt-in that
  lets the sync-only copy read their mail for a retrieval index, through a
  separate `Mail.Read`-only registration; the lifetime, every way it ends, the
  stop record, and what every read passes
- [Index changes webhook](index-changes.md) — off by default: other systems
  the firm runs ask this server to check, rebuild or stop what the index holds
  for a mailbox or site, each with its own limited credential, under a rebuild
  cap.
- [Search index console](index-console.md) — off by default: opting a mailbox
  in and out, picking shared sites, clearing a person, a site or the firm, and
  what counts as cleared; the suspend and end-all switches
- [Chosen sites](index-sites.md) — off by default: shared sites an
  administrator picks, read by the sync-only copy with its own managed
  identity and `Sites.Selected`; label support and its proof, the tripwire,
  the permission alerts it checks are live, and turning it on in order
- [The site identity script](site-identity-script.md) — granting and removing
  the identity's access to one site, and auditing every permission and site
  grant it holds against the picked sites, with an administrator's own sign-in
- [Entra setup](entra-setup.md) — the app registration, redirect URIs, client
  secret, and the delegated permissions to consent, in order
- [Operations runbook](operations-runbook.md) — day-two operations: rotating
  secrets and keys, reading logs, the reserved-path trap, containment
- [Incident response](incident-response.md) — detection sources, triage, the
  kill switch, evidence to preserve, who to notify, post-incident rotation
- [Calendar access controls](calendar-access-controls.md) — how calendar reads
  and writes are gated
- [Calendar resources](calendar-resources.md) — booking room and equipment
  mailboxes as resource attendees, reading their responses, and why Graph
  cannot list equipment
- [SharePoint search access controls](sharepoint-search-access-controls.md) —
  how deny lists and the site allow-list apply to both search surfaces
- [Sensitivity label blocking](sensitivity-labels.md) — refusing files, mail
  and events that carry a Purview label the organization blocks from AI: setting
  the list, what is checked, fail-closed rules, tenant prerequisites, how
  encrypted files come back through Graph, and what is not covered
- [Using this server from Claude Cowork](claude-cowork.md) — installing the
  desktop extension for Cowork sessions, checking the connection, and the
  instructions block that makes this server the source of truth
- [Mail signatures](mail-signatures.md) — why drafts carry no Outlook
  signature, embedding a signature logo with `contentId`, and the proposal for
  a stored signature the mail tools add themselves
- [Settings backup](settings-backup.md) — the write-once snapshot of every
  policy and per-person setting taken on each change, what it holds and leaves
  out, and point-in-time restore from the console or the command
- [Agent API keys](agent-api-keys.md) — a narrower credential a user mints for
  an app or agent, bound to their own session; policy, lifecycle, routes
- [SharePoint MCP server spec](sharepoint-mcp-server-spec.md) — the SharePoint
  tool surface
- [Retrieval hooks](retrieval-hooks.md) — proposal: why there is no
  retrieval index in this server, an optional tool on Microsoft's Retrieval
  API, and the change feed and live re-read an outside index would use
- [Index sync loop](index-sync.md) — off by default, in the sync-only copy
  only: asks an outside index what is due and sends it opted-in mail through
  index grants, at a private address only; the full-resync cap, two requests
  per mailbox, and the firm-wide off switch
- [Index change feed](index-change-feed.md) — the internal, off-by-default
  feed of changes in one mail folder or drive for the server's own index
  sync: opaque cursors bound to grant and source, a policy revision, and
  every rule applied before an id leaves
- [Index batch read and check](index-batch.md) — off by default: the internal
  functions an outside index's sync uses to read mail and site files as clean,
  numbered chunks and to check that what it holds is still allowed; no tool,
  no route
- [Search by meaning](search-by-meaning.md) — off by default: the
  `search_by_meaning` tool, its backends, the partition list built from the
  session, the live read of every hit, the refusal codes and the keyword
  fallback
- [Evaluation search](eval-search.md) — off by default, for a short-lived
  evaluation of a search index only: `eval_search`, offered only to an agent
  key an administrator marks for the participant, asks the index alone and
  reads every hit live as them; the key never reaches the index
- [Search by meaning: the access test](search-by-meaning-access-test.md) —
  two people with different access, on every change against a fake Graph and
  before go-live against a real site; what counts as a leak, and the mutants
  CI proves it catches
- [Search by meaning: tags](search-by-meaning-tags.md) — off by default: a
  SharePoint list of deal, client and subject names, read as the person asking
  so a name behind a wall is never matched or revealed; names in a question
  boost, names the agent gives filter, and only numbers reach the index
- [Sync-only copy](sync-copy.md) — running the image a second time with no
  tools, routes, address or sign-in, as a separate app with its own managed
  identity that the answering app never carries, and the checks that hold it
- [Supply chain](supply-chain.md) — the SBOM and signed provenance on each
  release, the provenance on each deployed image, and how to verify both
- [Dependabot](dependabot.md) — which dependency updates merge on their own
  (patch and minor, every check green, never a major), what that rests on, the
  merge token it needs, and the DCO exemption for Dependabot's own commits
- [Installer release gates](installer-release-gates.md) — the three checks the
  public install routes pass on every pull request, against the source and the
  built image, and how to run them against a deployment
- [Trivy suppressions](trivy-suppressions.md) — why each image-scan finding is
  suppressed, and what would un-suppress it
- [Zone redundancy](zone-redundancy.md) — the template option that spreads
  replicas across availability zones in a virtual network, the network's
  layout, and moving an existing install to a new environment and back
- [Work IQ probe](work-iq-probe.md): a script an operator runs by hand to
  check whether Microsoft Work IQ's mail results map to message ids this
  server can read as the same person, and what the calls cost; numbers only
- [Scale review](scale-review.md) — what fails first in very large tenants:
  storage fan-out, memory, paging, throttling, observability, ranked with
  evidence and the work it implies

- [Releases](releasing.md) — what a version number promises a deployment, the
  changelog format, how a release is cut, and pinning an instance to one
- [Deployment pattern](deployment-pattern.md) — proposal: how an instance
  stays current with releases without a fork that drifts, and the first-deploy
  shortcuts evaluated against the go-live checklist

Deployment is [`.github/workflows/deploy.yml`](../.github/workflows/deploy.yml),
which is inert until you set `DEPLOY_ENABLED`. The Bicep templates are under
[`infra/`](../infra). Start from the README's
[Deploying your own instance](../README.md#deploying-your-own-instance).
