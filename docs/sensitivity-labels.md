# Sensitivity label blocking

An administrator can name Microsoft Purview sensitivity labels that this server
must never return to an agent. A file, message or calendar event carrying one of
those labels is refused before its content leaves the server, and the refusal
is audited with the label id.

This is the same control as "Blocked sensitivity labels" in Claude's own
Microsoft 365 connector (Organization settings > Data and privacy). That setting
runs inside Anthropic's connector and does nothing for a custom MCP server like
this one, so a tenant that relies on it has to set the list here as well.

It is a label check, not content inspection. Nothing here looks inside a file or
message for regulated data. See [What it does not cover](#what-it-does-not-cover).

## Setting the list

A blocked label is a deny entry of type `label` whose value is the label's id, a
GUID. Get the ids with Security & Compliance PowerShell:

```powershell
Get-Label | Format-Table Name, Guid
```

Labels come from four places, and a request is refused if any of them names the
label:

| Source | Who sets it | Who can remove it |
|---|---|---|
| `DEFAULT_BLOCKED_SENSITIVITY_LABELS` on the Container App, a comma-separated list of ids | The deployment | Only a redeploy |
| Global list: admin console, **Global Deny List > Blocked Sensitivity Labels** | A Global Administrator | A Global Administrator |
| Personal list: web UI settings, **Personal Deny List > Blocked Sensitivity Labels** | The user, for their own sessions and keys | The user, or an administrator |
| An agent key's own entries (`POST /api/manage/deny-list/user` with `keyId` and `type: "label"`) | The key's owner, or an administrator narrowing it | The owner, where the tenant's key policy allows widening |

A user can add labels on top of the administrator's and can't remove them: the
global list lives in its own table, and only a Global Administrator can write to
it. On a delegated mailbox the mailbox owner's personal labels apply too, the
same as their personal deny entries.

The `/api/manage/*` routes take the admin console's browser session, so a
scripted change runs from the browser signed in as a Global Administrator, for
example from its developer console:

```js
await fetch('/api/manage/deny-list/global', {
  method: 'POST',
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify({ type: 'label', path: '5feba255-812e-446a-ac59-a7044ef827b5', description: 'Highly Confidential' }),
});
```

The value is stored lower case without braces. Anything that is not a GUID is
refused with `400`, so a label name can't sit in the list looking like a control
while matching nothing. Every change is in the audit log as
`policy.deny_list.global.add` (or `.remove`, `.user.add`, `.agent_key.add`), with
the entry before and after.

A change takes effect on the next tool call. Nothing is cached.

## What is checked

When at least one label is blocked, these calls check labels before returning
anything. With none blocked, the check makes no Graph calls at all.

| Surface | MCP tools | REST routes | How the label is read |
|---|---|---|---|
| OneDrive and SharePoint file content | `read_onedrive_file`, `read_file` | `GET /api/onedrive/files/{id}`, `GET /api/sharepoint/files/{id}` | Graph `extractSensitivityLabels` before the download, then the label written inside the file once the bytes are in hand |
| A drive file attached to mail | `send_mail`, `create_draft` (`driveItemId` or `siteId`/`itemId`) | the same on the REST send and draft routes | As above |
| SharePoint search hits | `search_sharepoint` | `GET /api/sharepoint/search` (which returns a content summary) | `extractSensitivityLabels` per returned hit |
| Message body | `read_message` | `GET /api/mail/messages/{id}` | The message's `msip_labels` property |
| Message previews | `list_messages`, `search_mail` | `GET /api/mail/search` | `msip_labels` per returned message; a blocked one is dropped from the results |
| Replies and forwards | `reply_to_message`, `reply_all_to_message`, `forward_message` | | `msip_labels` on the source message, because the draft quotes it |
| Attachment content | `get_attachments` with `attachmentId` | `GET /api/mail/messages/{id}/attachments?attachmentId=` | The parent message's `msip_labels`, then the label inside the attachment: Office and PDF metadata for a file, the `msip_labels` header for an attached email |
| Event body | `get_event` | `GET /api/calendar/events/{id}` | The event's `msip_labels` property |
| Files in folder listings | `list_onedrive`, `list_folders` with `includeFiles` | `GET /api/onedrive/folders` | As for file content: `extractSensitivityLabels` per listed file of a type that carries labels, then the label inside the file. A file a read would refuse is dropped, with its name, size and date |
| Event listings | `list_events` | `GET /api/calendar/events` | `msip_labels` per listed event; a blocked one is dropped, with its subject, times and attendees |
| Attachment lists | `get_attachments` without `attachmentId` | `GET /api/mail/messages/{id}/attachments` | The parent message's `msip_labels` refuses the whole list; then the label inside each Office or PDF file attachment and each attached email, and a blocked one is dropped |

A listing returns an item's name, subject, size and dates, not its content, but
those are the item's metadata and a file name or meeting subject can say as much
as the body. So a listing names only what a read would return. Folders carry no
label and are always listed, as are file attachments of a type that carries no label.
The REST SharePoint folder route returns folders only, so it has nothing to drop.

Which files are checked is decided by Microsoft's list of file types whose
uploaded label SharePoint and OneDrive extract and display
([supported file types](https://learn.microsoft.com/purview/sensitivity-labels-sharepoint-onedrive-files#supported-file-types):
Word `.doc .docx .docm .dot .dotx .dotm`, Excel `.xls .xlt .xla .xlc .xlm .xlw
.xlsx .xltx .xlsm .xltm .xlam .xlsb`, PowerPoint `.ppt .pot .pps .ppa .pptx .ppsx
.ppsxm .potx .ppam .pptm .potm .ppsm`), plus PDF, MP4 and Visio. That list is
`GRAPH_LABEL_EXTENSIONS` in `src/services/embeddedLabels.ts`, kept apart from
the formats the server can parse, so a type Graph labels is checked through
Graph whether or not its bytes can be read here. A test pins it to Microsoft's
list.

The label inside a file is read from `docProps/custom.xml` or
`docMetadata/LabelInfo.xml` for Word, Excel, PowerPoint and Visio (Open XML);
from the custom properties in the `\x05DocumentSummaryInformation` stream for the
legacy binary formats (`.doc`, `.xls`, `.ppt`, their templates and add-ins,
`.vsd`); and from the XMP metadata or information dictionary for PDF, including
metadata and object streams compressed with FlateDecode. A file of a type with
no parser of its own (`.ppsxm`, `.xlw`) is read as whichever container its bytes
are. In a legacy file a label counts as applied when its `_Enabled` property is
present at all, whatever its value, and in a PDF unless the value after the key
reads `false`: neither reader decodes every way a value can be written, and
refusing a file whose label was switched off is the fail-closed side of that.
PDF names written with `#xx` escapes are decoded before any of this is matched. The message property is the
named property `msip_labels` in the `PS_INTERNET_HEADERS` set, which Outlook and
Exchange write on a labelled item; the server reads it as a single-value
extended property.

### Fail closed

A refusal is the default whenever the label is in doubt:

- A file of a checked type (above) whose label Graph can't report (an error
  from `extractSensitivityLabels`, including `423` with `fileDoubleKeyEncrypted`,
  `fileDecryptionNotSupported` or `fileDecryptionDeferred`) is refused, unless
  the file's own bytes carry a readable label that is not blocked.
- An encrypted Office file or encrypted PDF with no label Graph reports is
  refused. Its label can't be told apart from no label. The same goes for a
  legacy Office file protected with Rights Management (a `\x06DataSpaces`
  storage) that carries no readable label, and a compound file the reader can't
  parse.
- A PDF with a stream the reader can't decode is refused, **even when it shows a
  label elsewhere**: one label found doesn't prove another isn't in the part
  that wasn't read. When a label the reader did find is blocked, the audit row
  names it; otherwise the reason is the unreadable part. The same holds for an
  encrypted PDF. The reader tokenizes the file the way a PDF reader does (comments,
  `#xx` name escapes, strings, nested dictionaries, indirect references), and
  decodes **every** stream, not only those whose dictionary says they are
  metadata, because a label reader follows the catalog's `/Metadata` reference
  to whichever stream it names. A filter or parameter given by reference is
  resolved. No filter and `/FlateDecode`, with or without a PNG predictor, are
  decoded. The only streams left unread are images whose filters are all image
  codecs (`/DCTDecode`, `/JPXDecode`, `/CCITTFaxDecode`, `/JBIG2Decode`). Any
  other filter or filter chain, a reference that doesn't resolve (an object
  inside an object stream included), a duplicated dictionary key, an
  external-file stream, a corrupt or truncated stream, a file the tokenizer
  can't read, and a `stream` keyword in the raw bytes that the tokenizer didn't
  reach all make the PDF unreadable. This is what applies to a PDF mail
  attachment, which has no Graph report to fall back on. For a drive file a
  label Graph reports still decides, since SharePoint read the whole file.
- A message whose class marks it encrypted (S/MIME envelope, Rights Management)
  and that carries no readable label is refused. A signed-only message is not.
- A failed read of a message's or event's label refuses the item. A list drops it.
  The same goes for a listed file or attachment whose label read fails, and
  for a listed file that can't be downloaded to read the label inside it,
  including one over the read size limit (`MAX_READ_FILE_BYTES`), and for a
  listed file or attachment the listing's download budget can't cover (see
  Cost).
- If the blocked-label list itself can't be read from storage, every checked item
  is refused, the same way the deny list fails closed.

Other file types (text, images, archives) are not checked. Nothing in Microsoft
365 reports a label for them.

### What a refusal looks like

The agent gets an error that starts `Refused by sensitivity label policy`, naming
the label id or why no label could be read. A REST route returns `403` with the
same text. In a list (`list_messages`, `search_mail`, search hits, folder and
event listings, attachment lists) the item is left out and the rest are
returned. The one exception is an attachment list on a message whose own label
is blocked, which is refused whole, like reading the message.

Every refusal writes an audit row with `result: denied`, the tool or route as
`operation`, the item's Graph path as `resource`, and a `reason` of either
`sensitivity label <id> blocked` or `sensitivity label unreadable: <why>`. Rows
carry ids and paths, never content, the same as every other audit row.

### Cost

With a label blocked, each checked file is one extra Graph call
(`extractSensitivityLabels`), and each checked message or event is one extra
`GET`. Lists check only the items they are about to return, five at a time. A
search with `maxResults` 25 makes up to 26 extra calls. A folder listing checks
each file of a type that carries labels on the page the way a read does: one
`extractSensitivityLabels` call, then a download to read the label inside the
file, unless the reported label is already blocked. Checking only what Graph
reports would name files a read refuses: Graph reports no label for a file
labelled before label support was on, or while a new label replicates.

Those downloads are bounded per listing, because a listing returns no content
and must not cost what 200 reads would. The `extractSensitivityLabels` calls run
five at a time; the downloads run one at a time, so a listing holds at most one
file in memory. Each listing also has a per-file cap, a total byte budget and a
deadline, set by the settings below. A file over the per-file cap, one the
remaining budget can't cover, and every file still unchecked at the deadline are
dropped from the listing (fail closed) and audited with the reason. The
deadline starts before the listing's first label call and covers every Graph
request the check makes: the label calls, an attachment list's parent-message
label read, and the downloads. Its abort signal is attached to each request, and
every wait on a request or on the next chunk of a stream is raced against it, so
a request that never answers or a stream that stops yielding releases the
listing at the deadline rather than at the ingress timeout. With the
defaults a folder of 200 Office files downloads 64 MB at most, and large
unlabelled files late in a big folder can drop out of its listing while label
blocking is on. They stay readable by id, and an operator who needs them listed
can raise the budget.

| Setting | Default | Bounds |
|---|---|---|
| `LABEL_LISTING_MAX_FILE_BYTES` | `33554432` (32 MB) | Largest file or attachment a listing downloads to read its label. A listed size over it is dropped before any download, and a download stops as soon as its bytes cross it |
| `LABEL_LISTING_MAX_TOTAL_BYTES` | `67108864` (64 MB) | Bytes one listing may download across all its files or attachments |
| `LABEL_LISTING_DEADLINE_MS` | `60000` | Time one listing may spend reading labels, label calls and downloads together, well under the 240 second ingress timeout |

Unset, `0` or invalid values use the default, so a typo never removes a bound.

An attachment list reads each Office or PDF
attachment and each attached email to find its label, which downloads it,
under the same one-at-a-time budget. A hit,
message, file, event or attachment dropped for its label leaves the page short
rather than fetching more.

## Tenant prerequisites

The label check is only as good as what Microsoft 365 reports.

- **Sensitivity labels for SharePoint and OneDrive** must be on
  (`Set-SPOTenant -EnableAIPIntegration $true`, or Purview > Information
  Protection > Sensitivity labels > Turn on now). Without it SharePoint can't
  process encrypted files and may report no label for them.
- **PDF support** (`Set-SPOTenant -EnableSensitivityLabelforPDF $true`) for
  SharePoint to report labels on PDFs.
- **Co-authoring for files encrypted with sensitivity labels**, which Anthropic's
  connector also lists as a prerequisite for label detection.
- **Files labelled before label support was enabled** aren't recognised by
  SharePoint until they are downloaded and uploaded again, or edited. The server
  also reads the label inside the file, which covers an unencrypted file in that
  state. An encrypted one comes back as an encrypted package with no label Graph
  reports, and is refused.
- **New labels replicate** to SharePoint over about an hour. A file labelled
  before that may not report its label yet, and the same in-file check applies.

The Graph permission is already granted: `extractSensitivityLabels` needs
`Files.Read.All` or higher, and the server holds `Files.ReadWrite.All`.

## How a label-encrypted file comes back through Graph

This is what decides whether an encrypting label protects content from an agent
even when the label is not on the blocked list.

From Microsoft's documentation for
[sensitivity labels in SharePoint and OneDrive](https://learn.microsoft.com/purview/sensitivity-labels-sharepoint-onedrive-files):

- **Download (`driveItem/content`).** "When users download or access these
  files from SharePoint or OneDrive, the sensitivity label and any encryption
  settings from the label are enforced and remain with the file." A delegated
  download is a download, so `read_file` and `read_onedrive_file` get the
  encrypted package: for Office files an OLE compound file rather than readable
  XML. Text extraction would get nothing out of it. The server returns it as
  base64 like any binary file, and the label check refuses it when its label is
  blocked or can't be read.
- **Search.** With label support on, "SharePoint and OneDrive [are] able to
  process the contents of Office files and optionally, PDF documents that have
  been encrypted by using a sensitivity label", and search covers them. So a
  search result's summary can carry plaintext from a file whose download is
  ciphertext. This is why search hits are checked, and why the REST search route,
  which returns the summary, is covered. Files encrypted with Double Key
  Encryption, a hold-your-own-key topology, or an expiring access setting aren't
  processed and aren't returned in search at all.
- **Converted downloads (`?format=pdf`).** Reported to come back without the
  label. The server never requests a converted download, so nothing reaches an
  agent this way.
- **Mail protected by an encrypting label.** Exchange stores it as a Rights
  Management message. The label check reads `msip_labels` on the item, so a
  blocked label is refused whatever Graph would return for the body, and an
  encrypted message whose label can't be read is refused.

**Not yet confirmed against a live tenant.** The download, search-summary and
mail behaviour above comes from Microsoft's documentation, not from a test. To
confirm on an instance, label a test file and a test message with an encrypting
label that is not blocked, then call `read_onedrive_file` (expect base64 of an
OLE file, beginning `0M8R4KGx`), `search_sharepoint` and the REST search route
on a phrase from the file (look at whether `summary` carries the phrase), and
`read_message` (look at whether `body` is readable). Then block the label and
check that all three are refused and audited. Also call `read_onedrive_file`
on an unlabelled legacy `.doc` or `.xls` with a label blocked: if
`extractSensitivityLabels` errors for legacy formats rather than returning an
empty list, fail-closed refuses every legacy Office file while a label is
blocked, and that belongs in this doc. Record what you find here.

## What it does not cover

- **Names in other listings.** `list_folders_mail`, `list_calendars`,
  `list_sites` and the other container listings name folders, calendars and
  sites, which carry no item label. A container label on a site or group is not
  read (see below).
  A link attachment (`referenceAttachment`) is listed by name; the cloud file it
  points to is checked when it is read.
- **Writes and moves.** Overwriting, moving, renaming or deleting a labelled file
  or message is not refused. Read-only mode and the deny lists are the controls
  for that.
- **OneNote, Planner, Teams and contacts.** No label is read on these.
- **SharePoint list items** (`list_sharepoint_list_items`) are returned as fields,
  and lists carry no file label.
- **Other file types.** Only the types above are checked. An MP4 is checked
  through Graph only; nothing in its bytes is read.
- **Container labels.** A label on a Team, group or site (as opposed to a file) is
  not read. The SharePoint site allow-list is the control for sites.
- **DLP.** Nothing inspects content for regulated data before it reaches the
  model. Purview DLP policies act inside Microsoft 365, not on what this server
  returns.

## Code

- [`src/services/sensitivityLabels.ts`](../src/services/sensitivityLabels.ts):
  the gate every surface above calls
- [`src/services/embeddedLabels.ts`](../src/services/embeddedLabels.ts): reading a
  label out of Office, PDF and MIME bytes
- [`src/services/labelPolicy.ts`](../src/services/labelPolicy.ts): loading the
  blocked list from the deny-list tables
- Tests: `sensitivityLabels.test.ts`, `sensitivityLabelEnforcement.test.ts`,
  `sensitivityLabelListings.test.ts`
