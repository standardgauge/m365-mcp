# Work IQ probe

Microsoft's Work IQ has a `retrieve` tool that searches the signed-in user's
mail and files by meaning and returns passages with source metadata. It could
serve as a search backend for this server, but only if each email result can be
turned into a Graph message id that this server reads itself, as the same
person. That read is what applies the server's own rules (services, read-only,
deny lists, the sensitivity label gate) before anything reaches an agent.
Microsoft's documentation lists `resourceId`, `webUrl`, `entityUrl` and
`messageId` on a result and doesn't say which, if any, is the message's Graph id.

[`scripts/work-iq-probe.js`](../scripts/work-iq-probe.js) answers that, and
records how long the calls take and what they cost as far as the API shows it.

It is a script an operator runs by hand. The server doesn't load it, and it adds
no tool, route or setting. An instance that never runs it behaves exactly as
before.

## What it does

1. **Preflight, before any billable call.** It reads the Work IQ token's claims
   (`oid`, `scp`, `exp`) and asks the server who the agent key belongs to
   (`GET /api/auth/me`). It refuses to go on unless they are the same person,
   the key is read-only with `read_message` available, Work IQ negotiates MCP
   protocol version `2025-06-18`, and Work IQ lists `retrieve`. Every request
   to Work IQ carries `MCP-Protocol-Version: 2025-06-18`, which Microsoft's
   connection contract requires.
2. **Retrieve.** It calls `retrieve` with `strategy: "grounding"` and the
   `Email` capability, one query per call, cycling through the queries file,
   until it has made `--max-calls` calls (default 100, and 100 is the most it
   will make).
3. **Map.** For each email result, up to `--results-per-call` (default 5), it
   takes every field that could hold a message id: the last segment of
   `entityUrl`, `resourceId`, `messageId`, and the `ItemID` in `webUrl`. It
   tries each as given and, where it contains `+` or `/`, in base64url form
   (Outlook links carry standard base64; Graph REST ids use base64url).
4. **Check.** It reads each candidate through this server's `read_message`
   with the agent key, once per distinct id. A read that succeeds is checked
   against the result's own metadata where there is any: the Outlook link, the
   internet message id, or a timestamp within a minute of the message's
   received or sent time. Then the message is dropped.
5. **Stop** at the call limit, or at the first HTTP 401, 403 or 429 from Work
   IQ, or at the first `retrieve` call that fails in any other way: an error
   result (a policy denial among them, with or without a `recoveryAction` or
   `retryAfterSeconds`), a tool error, or a non-200 response. Nothing is
   retried.

It prints counts, durations, field names, fixed error codes and the UTC window
of the run. It never prints, logs or writes a query, a passage, a title, a
subject, a sender, a body or an id. `src/__tests__/workIqProbe.test.ts` runs it
over a fixture seeded with marker strings and fails if any of them reach the
output or the report file.

## Try it without a tenant

```bash
node scripts/work-iq-probe.js --replay scripts/work-iq-probe.replay.json --max-calls 6
```

The replay fixture is synthetic: invented ids, passages and messages in the
shape of Microsoft's published `retrieve` response. To replay responses you
recorded yourself, copy its shape. Don't commit a recording of real mail.

## Running it for real

Do this in a test tenant, or as a person who agrees to have their own mailbox
searched. The probe only reads, and only that person's mail.

### 1. Tenant prerequisites

These are Microsoft's, from the `retrieve` documentation:

- Work IQ is enabled for the tenant, and Work IQ MCP isn't blocked by policy.
- Usage-based billing for Copilot Credits is set up, and the person running the
  probe is assigned to a spending policy that includes the Work IQ API. Calls
  are billed to that policy. A Copilot license isn't required.
- An app registration with the delegated `WorkIQAgent.Ask` permission and admin
  consent. Microsoft describes that permission as read and write access to
  Microsoft 365 data through Work IQ, so use a registration made for this
  probe, not this server's own, and delete it when you are done. Turn on
  **Allow public client flows** so the device code flow below works.

### 2. A Work IQ token

Device code flow, as the person whose mail will be searched:

```bash
TENANT=<tenant id>
CLIENT=<the probe app registration's client id>
SCOPE='api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask'

curl -s "https://login.microsoftonline.com/$TENANT/oauth2/v2.0/devicecode" \
  -d client_id="$CLIENT" -d scope="$SCOPE" | tee /tmp/dc.json | jq -r .message
# sign in as the message says, then:
export WORKIQ_TOKEN=$(curl -s "https://login.microsoftonline.com/$TENANT/oauth2/v2.0/token" \
  -d grant_type=urn:ietf:params:oauth:grant-type:device_code \
  -d client_id="$CLIENT" -d device_code="$(jq -r .device_code /tmp/dc.json)" | jq -r .access_token)
rm /tmp/dc.json
```

The access token lasts about an hour. The probe refuses one that expires within
five minutes. No refresh token is kept.

### 3. An agent key for the same person

Signed in to the instance as the same person, mint an agent key under **My
Settings → Agent Keys** ([agent API keys](agent-api-keys.md)) with **mail
only, read-only**, and the shortest expiry the form allows. The probe refuses a
key that can write, or one that belongs to someone else.

```bash
read -rs PROBE_AGENT_KEY && export PROBE_AGENT_KEY
```

### 4. Queries

Write 10 to 20 questions about that person's own mail, one per line, the way
they would ask an agent: "what did the vendor say about the renewal", not a
keyword. Lines starting with `#` are skipped. Keep the file out of any
repository.

### 5. Run

Replay first, then a short live run, then the full one:

```bash
node scripts/work-iq-probe.js --replay scripts/work-iq-probe.replay.json
node scripts/work-iq-probe.js --live https://mcp.example.com --queries queries.txt --max-calls 5
node scripts/work-iq-probe.js --live https://mcp.example.com --queries queries.txt --max-calls 100 --report probe.json
```

`WORKIQ_MCP_URL` overrides the Work IQ endpoint, which defaults to
`https://workiq.svc.cloud.microsoft/mcp`.

Exit codes: 0 when the run made all its calls; 1 when a preflight check failed
or the run stopped early; 2 on a usage error.

### 6. Afterwards

Revoke the agent key, `unset WORKIQ_TOKEN PROBE_AGENT_KEY`, delete the queries
file, and delete the probe's app registration (or remove its consent) unless
you plan another run.

## Reading the output

- **retrieve calls**: attempted, completed and failed, with failures by Work IQ
  `errorCode` or HTTP status. A failed call may still be billed.
- **window**: the run's start and end in UTC, for matching against the bill.
- **results**: every result, how many were email, and how many were examined.
- **latency**: min, median, 95th percentile, max and mean in milliseconds, for
  `retrieve` and for `read_message`.
- **mapping**, one line per field and form: how many results carried it, how
  many of those read successfully as the same person, how many reads matched
  the result's metadata, how many contradicted it, how many had nothing to
  compare, and how many came back with the same id that was asked for.
- **id shape**: per field, how many values look like an Outlook item id, an
  internet message id (`<local@domain>`), or neither. A field full of internet
  message ids can't be read by id; it would need a search by
  `internetMessageId` first.
- **best field**: the field and form with the most confirmed reads.
- **cost**: any numeric field or response header whose name mentions credits,
  usage, billing, cost, consumption or meter, summed over the run and scaled to
  100 calls. Microsoft's documentation describes no such field, so expect the
  line that says the API showed none. Then read the cost from the Copilot
  Credits usage for the spending policy, over the printed window, once the
  report has caught up.

**Mapping works** when one field reads successfully and matches the result's
metadata for nearly every examined email result, with no contradictions. Any
contradiction means that field can point at a different message than the
passage came from, and it isn't safe as the id. Reads that succeed with nothing
to compare are unconfirmed: write queries whose results carry dates, or replay
the run's report against a mailbox you can check by hand.

The JSON report written by `--report` holds only the numbers above and can be
shared. The queries file can't.

## Tests

`src/__tests__/workIqProbe.test.ts`: nothing from the fixture reaches stdout,
stderr or the report; the call limit holds and can't be raised past 100; the
run stops at 401, 403, 429 and at the first error result, a policy denial
with no recovery metadata included; each preflight refusal makes
no `retrieve` call; per-field mapping counts; base64url conversion; latency and
cost sums; event-stream responses.
