# Mail signatures

Why a draft or message written through this server carries no Outlook
signature, how a caller puts one in today, and a proposal for storing a
signature on the server so the mail tools add it themselves. The proposal is
open: section 3 lists the decisions it needs before anyone builds it.

## 1. Why there is no signature

Outlook signatures are added by the Outlook client while the user is
composing. Exchange never sees them as part of the mail-sending path. Every
mail tool here builds its message through Microsoft Graph instead:
`create_draft` and `send_mail` with `POST /me/messages` or `/sendMail`, and the
reply tools with `createReply`, `createReplyAll` and `createForward`. None of
those calls adds a signature, and nothing in this server adds one either.

The server cannot fetch the user's signature and append it. Graph has no
supported endpoint for a user's roaming signatures. `mailboxSettings` carries
automatic replies, time zone, language and working hours, and no signature.
The roaming signature lives in a hidden mailbox item that only Outlook's own
clients read, through endpoints with no published contract.

Two things that look like answers and aren't:

- **Exchange mail-flow rules** (transport rules with a disclaimer action) can
  stamp a signature on every outgoing message, organisation-wide. They apply
  at send time, so a draft created here still shows no signature while the user
  reviews it. That's an administrator's choice for the whole organisation, not
  something this server should depend on.
- **Third-party signature services** work the same way, or install an Outlook
  add-in. Neither reaches a message Graph creates.

## 2. Supplying your own signature

A caller that has the signature's HTML can put it in the body itself. Two
details decide whether it renders:

1. **The body has to be HTML.** `bodyType` defaults to `text`, and Graph shows
   a text body literally, markup and all. Pass `bodyType: "html"`.
2. **An image has to be an inline attachment.** A logo referenced by a web URL
   is blocked by most mail clients until the reader allows remote images.
   Embed it instead: attach the image with a `contentId` and reference it from
   the HTML as `cid:` plus that id.

`create_draft`, `send_mail` and `update_message` take `contentId` and
`isInline` on any item in `attachments`, whatever its source: base64
`content`, a OneDrive `driveItemId`, a SharePoint `siteId` + `itemId`, or a
local `path` through the stdio shim. The REST routes `POST /api/mail/drafts`,
`POST /api/mail/send` and `PATCH /api/mail/messages/{id}` take the same fields.

```json
{
  "subject": "Quarterly numbers",
  "to": ["alex@fabrikam.com"],
  "bodyType": "html",
  "body": "<p>Numbers attached.</p><p>Jordan Lee<br>Finance<br><img src=\"cid:logo\" alt=\"Contoso\" width=\"120\"></p>",
  "attachments": [
    { "path": "~/Documents/signature/logo.png", "contentId": "logo" }
  ]
}
```

The rules the server enforces:

- A `contentId` makes the attachment inline. `isInline` defaults to `true`
  when a `contentId` is set; `isInline: true` without a `contentId` is refused,
  because nothing in the body could point at the image.
- A `contentId` is the bare id: no `cid:` prefix and no angle brackets. It may
  use letters, digits, `.`, `@` and RFC 5322 atext punctuation, up to 255
  characters. Two attachments in one call can't share an id, compared without
  regard to case.
- An inline attachment on a text body is refused before anything is written,
  naming the attachment and the `bodyType` to set. `update_message` only
  checks this when the same call replaces the body; otherwise the draft keeps
  its own body, whose type the call doesn't know.

The server doesn't check that the body actually references each `contentId`.
An inline image the body never mentions is sent anyway, and most clients then
show it in the attachment list.

### Replies and forwards

`reply_to_message`, `reply_all_to_message` and `forward_message` take no
attachments, because Graph builds those drafts from the original message.
Adding a signature with a logo takes two calls:

1. Create the reply with the signature in `comment` and `bodyType: "html"`.
   Graph places `comment` above the quoted original, which is where a
   signature belongs.
2. Call `update_message` with the draft's id and only `attachments`, carrying
   the logo with the matching `contentId`. Without `body` in the call, the
   draft's body and quoted history are left alone. New attachments are added
   alongside any the draft already has, which on a forward includes the
   original's.

Then send it with `send_draft` as usual.

## 3. Proposal: a stored signature

**Status: proposed, not built. Decisions needed are in 3.4.**

Supplying the signature on every call works, but it means every client and
every agent has to carry the signature's HTML and its images, and keep them
current. A user should be able to save their signature once and have the mail
tools add it.

### 3.1 Behaviour

- A user saves one signature: HTML, a plain-text alternative, and up to a few
  inline images with their content ids.
- `create_draft`, `send_mail`, `reply_to_message`, `reply_all_to_message` and
  `forward_message` append it when the user has one saved. Each takes
  `includeSignature: false` to leave it out of that one message.
- On `create_draft` and `send_mail` the signature goes at the end of the body.
  On the reply tools it goes at the end of `comment`, so it lands above the
  quoted original, as Outlook places it.
- A `text` body with a saved signature becomes HTML. The text is escaped and
  its line breaks become `<br>` (the conversion `renderReplyComment` already
  does for reply comments), so an HTML signature with a logo can follow it.
- `update_message` and `send_draft` never add it. A draft that went through
  `create_draft` already has it, and adding it again on every edit would stack
  copies.
- The tools report whether a signature was added, so a caller that supplied
  its own can see the duplicate and pass `includeSignature: false` next time.

### 3.2 Where it is stored: the options

**A. Server-side storage, keyed by tenant and user.** The pattern
`UserEmailSettings` already uses: a table row under `PartitionKey = tenantId`,
`RowKey = userId`, holding the HTML and the text alternative. The images go in
the same row while they fit (Table storage allows 64 KiB per property and
1 MiB per entity, which bounds images to a few small logos) or in a blob
container under the same keys. The server appends the signature without
calling Graph, it can be audited like any other setting, and it needs no new
Graph permission. Its cost is a new stored data type, which the threat model
and the go-live data inventory then have to cover.

**B. A draft in the user's own mailbox.** The user composes the signature in
Outlook, in a draft with a fixed subject or a fixed category, and the server
copies that draft's body and inline attachments onto each new message. The
user edits it with Outlook's own editor, nothing new is stored server-side, and
`Mail.ReadWrite` already covers it. Every mail write then costs two to three
more Graph calls, the draft is easy to delete or edit by accident, a deny list
on Drafts disables it silently, and finding "the" signature draft by subject
or category is fragile.

**C. Nothing stored; callers keep supplying it.** Section 2 already makes this
work. No server change, but every agent and client carries the signature, and
the images either pass through model context or need the stdio shim's local
paths.

**D. Read the Outlook roaming signature.** Rejected. The only route is an
undocumented Outlook web endpoint with its own token audience; it could change
or vanish without notice, and depending on it would break every deployment
the day it does.

**Recommendation: A.** It is the only option where the signature is the same
on every call, costs nothing per message, and is set through a path this
server controls and audits. B's appeal, editing in Outlook, is real, but it
trades that for a silent failure whenever the draft goes missing, the same
class of failure the deny-list and label checks fail closed to avoid.

### 3.3 Setting it

A signature that is appended to every outgoing message is an attractive target
for a prompt-injected agent: one write puts a link of the attacker's choosing
under everything the user sends. So who may set it matters more than where it
lives.

- The admin console's self-service settings page, under the user's own
  signed-in session, and a REST route behind the same session: always allowed.
- An MCP tool to read it (`get_mail_signature`): always allowed.
- An MCP tool to set or clear it: see 3.4. If it exists, agent API keys
  (docs/agent-api-keys.md) should not be able to call it, and every change is
  audited with the old and new content hash.
- An administrator may want a tenant default or a lock, as email output mode
  has (`EmailOutputModePolicy`). That is a follow-up, not part of the first
  cut.

Limits, enforced on save: HTML up to 32 KiB, at most five images, each under
the 3 MB inline-attachment limit and all of them together under 1 MiB, image
types limited to PNG, JPEG and GIF, and the HTML checked so that each `cid:`
it references has an image saved with that id.

### 3.4 Decisions needed

1. **Storage: A, B or C?** Recommended: A.
2. **Can an agent set the signature through MCP, or only the user through the
   console?** Recommended: console and REST only at first; MCP read-only.
3. **Default on or off?** Recommended: on once a signature is saved, with
   `includeSignature: false` per call. Off by default would leave the reported
   problem in place for anyone who doesn't know to ask.
4. **One signature per user, or one per `from` address?** Users who send as an
   alias or from a shared mailbox may want different ones. Recommended: one
   per user first; key the storage so a per-address signature can be added
   without a migration.

Confirm the reported symptom before building: whether the user saw markup
shown as text, a logo missing or arriving as an attachment, or no signature at
all. The first two are fixed by section 2; only the third needs this proposal.
