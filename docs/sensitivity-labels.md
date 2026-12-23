# Sensitivity label blocking

An administrator can name Microsoft Purview sensitivity labels that this server
must never return to an agent. A file, message or calendar event carrying one of
those labels is refused before its content leaves the server, and the refusal
is audited with the label id.

It has the same goal as "Blocked sensitivity labels" in Claude's own Microsoft
365 connector (Organization settings > Data and privacy), but it is not the
same control. That setting runs inside Anthropic's connector and does nothing
for a custom MCP server like this one, so a tenant that relies on it has to set
the list here as well. The two differ on reads as well as writes
([Anthropic's article](https://support.claude.com/en/articles/18549037)):

| | Anthropic's connector | This server |
|---|---|---|
| Folder listings | Lists a blocked file by name, size, modified time and link | Drops a blocked file from the listing, name and all, once Microsoft reports its label ([gap](#a-label-microsoft-hasnt-registered-yet)) |
| Calendar events | Not checked; a blocked invitation can be read as an event | Checked through `msip_labels` |
| OneNote, Loop and Whiteboard | Refused whenever the list has any label, whatever their own label | Not checked |
| Renaming, moving, copying and deleting a blocked file; replying to, forwarding, moving or changing a blocked email | Refused | Not refused; this server gates reads, previews and reply drafts only |

See [What it does not cover](#what-it-does-not-cover).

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
| OneDrive and SharePoint file content | `read_onedrive_file`, `read_file` (raw or `format: "text"`) | `GET /api/onedrive/files/{id}`, `GET /api/sharepoint/files/{id}` | Graph `extractSensitivityLabels` before the download, then the label written inside the file once the bytes are in hand. Text extraction runs only on bytes this check has released |
| A drive file attached to mail | `send_mail`, `create_draft` (`driveItemId` or `siteId`/`itemId`) | the same on the REST send and draft routes | As above |
| SharePoint search hits | `search_sharepoint` | `GET /api/sharepoint/search` (which returns a content summary) | `extractSensitivityLabels` per returned hit. When it reports no label, the label inside the file too, read within the inspection bound ([below](#a-label-microsoft-hasnt-registered-yet)) |
| Message body | `read_message` | `GET /api/mail/messages/{id}` | The message's `msip_labels` property |
| Message previews | `list_messages`, `search_mail` | `GET /api/mail/search` | `msip_labels` per returned message; a blocked one is dropped from the results |
| Replies and forwards | `reply_to_message`, `reply_all_to_message`, `forward_message` | | `msip_labels` on the source message, because the draft quotes it |
| Attachment content | `get_attachments` with `attachmentId` (raw or `format: "text"`) | `GET /api/mail/messages/{id}/attachments?attachmentId=` | The parent message's `msip_labels`, then the label inside the attachment: Office and PDF metadata for a file, the `msip_labels` header for an attached email |
| Event body | `get_event` | `GET /api/calendar/events/{id}` | The event's `msip_labels` property |
| Event moves | `move_event` | | `msip_labels` on the source event. Graph has no native event move, so the tool copies the event and deletes the original, and the copy carries no label: a blocked or unreadable source is refused before anything is written |
| Folder listings | `list_onedrive`, `list_folders` (with `includeFiles`) | `GET /api/onedrive/folders` | `extractSensitivityLabels` per listed file; a blocked file is dropped, name and all. Folders carry no file label and are listed. The REST SharePoint folder route lists folders only. When Microsoft reports no label, the file is listed without its bytes being read, so its name can appear while Microsoft hasn't registered its label ([below](#a-label-microsoft-hasnt-registered-yet)) |
| Event lists | `list_events` | `GET /api/calendar/events` | `msip_labels` per listed event; a blocked one is dropped, subject and all |
| Subjects echoed by writes | `move_message`, `update_message`, `update_event` | `POST /api/mail/messages/{id}/move`, `PATCH /api/mail/messages/{id}`, `PATCH /api/calendar/events/{id}` | `msip_labels` on the item after the write (a moved message at its new id). The write goes ahead; `subject` is left out of the response when the label is blocked or can't be read, and the withholding is audited |
| Free/busy | `get_schedule` | | Not read: a free/busy block carries no event id and no label. While any label is blocked, or the policy can't be read, no subjects are returned and each schedule carries `subjectsWithheld` |
| Attachment lists | `get_attachments` without `attachmentId` | `GET /api/mail/messages/{id}/attachments` | The parent message's `msip_labels`, which refuses the whole list; then each file attachment, whatever its name, and each attached item, is fetched and judged by the label inside it, and dropped when blocked or unreadable |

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

A name is only a name, though. Renaming a labelled `.docx` to `report.zip`
(`move_onedrive_item` with `newName`, or in the OneDrive web client) or
attaching it to mail as `.bin` or with no extension changes nothing about its
label, so a file of any other type is still checked. Graph is asked for every
drive file's label, and a blocked label it reports refuses the file; an error
from Graph for a type it doesn't label refuses nothing on its own. Whenever the
bytes are in hand they are judged by what they are rather than what they are
called: a compound file (the legacy Office formats, and every encrypted Office
file), a zip that is an Open XML package (it has a `[Content_Types].xml` part),
or a file that starts `%PDF-` is read as that format, and a blocked label inside
it, or a label it can't read, refuses it. An ordinary zip archive or a text
file is not one of those and is returned as before.

In a listing or a search hit no bytes are in hand. When Graph can't read the
label of a file whose name isn't label-capable, the name can't be trusted to
say what the file is, so its content is read for the verdict only. Its first
bytes decide: a file that opens no label-capable format (a photo, a text file)
is listed after one chunk, and one that does is read in full and judged by the
label inside it. A file that can't be addressed, can't be read, or would need
more than the inspection bound (32 MiB, or `MAX_READ_FILE_BYTES` when that is
lower) is dropped, whatever its name.

### A label Microsoft hasn't registered yet

`extractSensitivityLabels` can answer `200` with an empty list for a file that
does carry a label. Seen on a test tenant: files labelled in Word, and files
uploaded with the label already inside them, came back with no label for
hours, while the label was under a day old. Microsoft says to allow up to 24
hours for a new label to reach every service, and documents the same gap for
files labelled before label support was turned on (see
[Tenant prerequisites](#tenant-prerequisites)). How often an established label
does this isn't known yet.

So an empty answer is not taken alone where the result carries the file's
text or stands as a lasting verdict:

- **A file read** already judges the label inside the bytes it downloads.
- **A search hit** carries a summary drawn from the file's text. When
  Microsoft reports no label, the file's content is read for the verdict only,
  as for a file Graph can't label: bytes that open no label-capable format
  keep the hit after one chunk, any other file is judged by the label inside
  it, and one that can't be read within the inspection bound, or whose label
  can't be read (an encrypted file, say), is dropped, summary and all.
- **The index's check** ([index batch](index-batch.md)) reads the file's
  label from its bytes in the same way, unless the index hands back the token
  from the read that last judged those bytes and neither the file nor the
  blocked-label list has changed since.
- **A folder listing** takes Microsoft's answer. It returns names, sizes and
  dates, never text, and checking every Office file's bytes costs a download
  per file: on a 200-file page of Office files, about 155 MB pulled and twice
  the time, where the lookup alone pulls nothing. **A file's name can appear
  in a listing while Microsoft hasn't registered its label.** Reading it is
  still refused, by the label inside the file.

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
- If the blocked-label list itself can't be read from storage, every checked item
  is refused, the same way the deny list fails closed.

Other file types (text, images, archives) are not checked. Nothing in Microsoft
365 reports a label for them.

### What a refusal looks like

The agent gets an error that starts `Refused by sensitivity label policy`, naming
the label id or why no label could be read. A REST route returns `403` with the
same text. In a list (`list_messages`, `search_mail`, search hits, folder listings,
`list_events`, attachment lists) the item is left out and the rest are returned.

Every refusal writes an audit row with `result: denied`, the tool or route as
`operation`, the item's Graph path as `resource`, and a `reason` of either
`sensitivity label <id> blocked` or `sensitivity label unreadable: <why>`. Rows
carry ids and paths, never content, the same as every other audit row.

### Cost

With a label blocked, each checked file is one extra Graph call
(`extractSensitivityLabels`), and each checked message or event is one extra
`GET`. Lists check only the items they are about to return, five at a time. A
search with `maxResults` 25 makes up to 26 extra calls, and reads the content
of each hit Microsoft reports no label for, two at a time, never more than the
inspection bound each. A folder listing makes
one call per Office or PDF file in the page (up to 200 for `list_onedrive`), and
`list_events` one per event. A listed file Graph can't label also costs a
content read, usually a single chunk. An attachment list reads each file
attachment and attached item from `$value`, since Graph reports no label for an
attachment, two at a time and never more than the inspection bound: an attached
item, or a file with a label-capable name, whose listed size is over it is
dropped without being fetched, and any other file is dropped when its first
bytes show a label-capable format and its listed or streamed size is over it.
The bytes are judged and discarded, never encoded. An item dropped for its
label leaves the page short rather than fetching more.

One attachment list also has a deadline and a total byte allowance for this
work. The deadline (`LABEL_LISTING_DEADLINE_MS`, default 60 seconds) starts
before the parent message's label is read, and covers that read and every
attachment read after it. Each of those Graph requests carries the deadline's
signal, and each wait on a response or a chunk is raced against it, so a
request that never answers, or a stream that stops yielding, doesn't hold the
list past the deadline. The allowance (`LABEL_LISTING_MAX_TOTAL_BYTES`, default
64 MiB) counts every byte pulled across the list's attachments, so a message
with many large attachments can't pull them all. An attachment the deadline or
the allowance cuts off is dropped and audited (`the list ran out of time to
check labels`, `the list used up its byte allowance for checking labels`),
never listed unchecked. A parent label read the deadline cuts off refuses the
list.

## Tenant prerequisites

The label check is only as good as what Microsoft 365 reports.

- **Sensitivity labels for SharePoint and OneDrive** must be on
  (`Set-SPOTenant -EnableAIPIntegration $true`, or Purview > Information
  Protection > Sensitivity labels > Turn on now). Without it SharePoint can't
  process encrypted files and may report no label for them.
- **PDF support** (`Set-SPOTenant -EnableSensitivityLabelforPDF $true`) for
  SharePoint to report labels on PDFs.
- **Co-authoring for files encrypted with sensitivity labels.** Anthropic lists
  it for its own connector, with PDF support, as a setting without which
  "SharePoint may report no label for a file"
  ([Anthropic's article](https://support.claude.com/en/articles/18549037)).
  Microsoft's documentation describes co-authoring as changing where Office
  writes label metadata, and turning it on also turns on label support for
  SharePoint and OneDrive; it does not describe co-authoring as needed for
  SharePoint to report a label
  ([co-authoring](https://learn.microsoft.com/purview/sensitivity-labels-coauthoring)).
  Microsoft doesn't document it as required for this server's label reporting
  either. It is a tenant-wide change: newly and previously labelled files get
  their label metadata in the new location, and Microsoft warns not to turn it
  on while any app, service, script or tool in the tenant still reads the old
  one, or a labelled document can appear unlabelled to it
  ([metadata changes](https://learn.microsoft.com/purview/sensitivity-labels-coauthoring#metadata-changes-for-sensitivity-labels)).
  This server reads both locations, which says nothing about the tenant's other
  label consumers. Turn it on only after inventorying those and confirming each
  one reads the new location; it is not a prerequisite for this server.
- **Email in each blocked label's scope** (Purview), so Outlook can apply the
  label to mail and stamp `msip_labels`. On a Multi-Geo tenant, label support is
  turned on in each geo location.
- **Files labelled before label support was enabled** aren't recognised by
  SharePoint until they are downloaded and uploaded again, or edited. The server
  also reads the label inside the file, which covers an unencrypted file in that
  state. For an encrypted one Graph reports no label, and what its download
  returns is unverified (see the next section). If the bytes are the encrypted
  package, the label inside can't be read and the file is refused; if they come
  back decrypted, the label inside them is read and judged like any other.
- **New labels replicate** to SharePoint over about an hour, and Microsoft
  says to allow up to 24 hours for one to reach every service. A file labelled
  before then may not report its label yet. Reads, search hits and the index's
  checks read the label inside the file; a folder listing doesn't
  ([above](#a-label-microsoft-hasnt-registered-yet)).

The Graph permission is already granted: `extractSensitivityLabels` needs
`Files.Read.All` or higher, and the server holds `Files.ReadWrite.All`.

## How a label-encrypted file comes back through Graph

This is what decides whether an encrypting label protects content from an agent
even when the label is not on the blocked list.

Each item below quotes what a cited page says and marks everything beyond it as
unverified. The Microsoft page cited throughout is
[sensitivity labels in SharePoint and OneDrive](https://learn.microsoft.com/purview/sensitivity-labels-sharepoint-onedrive-files).
No page cited here describes what Graph returns for label-encrypted content, so every statement
about Graph's behaviour is unverified until the live-tenant test below is run.

- **Download (`driveItem/content`).** Microsoft's page says: "When users
  download or access these files from SharePoint or OneDrive, the sensitivity
  label and any encryption settings from the label are enforced and remain with
  the file."
  [Graph's download page](https://learn.microsoft.com/graph/api/driveitem-get-content)
  does not mention encryption or labels. So whether the server receives the encrypted package (for Office
  files an OLE compound file rather than readable XML) is unverified. The
  server holds no Rights Management client and returns whatever bytes Graph
  gives it as base64, like any binary file. The label check refuses the file
  when its label is blocked or can't be read.
- **Search.** Microsoft's page says enabling label support results in
  "SharePoint and OneDrive being able to process the contents of Office files
  and optionally, PDF documents that have been encrypted by using a sensitivity
  label", and lists search as supported for those files. It does not say what a
  Graph search result's summary contains for such a file: decrypted text,
  nothing, or something else. Whether a summary can carry text from an
  encrypted file is unverified. Because it can't be ruled out, search hits are
  checked, and so is the REST search route, which returns the summary. For the
  same reason, don't count on an encrypting label that is **not** blocked to
  keep a file's text out of a search summary. The same page says SharePoint and
  OneDrive can't process files encrypted with Double Key Encryption, with an
  on-premises key ("hold your own key"), or by a label whose user access
  expires, and that search won't work for the first two.
- **Converted downloads (`?format=pdf`), previews and thumbnails.** No cited
  page says how these treat an encrypted or labelled source;
  [Graph's convert page](https://learn.microsoft.com/graph/api/driveitem-get-content-format)
  does not mention encryption or labels. Their behaviour is unverified. The server never requests any of them, so
  nothing reaches an agent this way.
- **Mail protected by an encrypting label.** No cited page says what Graph
  returns as the body of a Rights Management message, so that is unverified.
  The label check reads `msip_labels` on the item, so a blocked label is
  refused whatever Graph would return for the body, and an encrypted message
  whose label can't be read is refused. An encrypted message whose label is
  readable and not blocked is returned as Graph gives it.

Encryption is not a substitute for blocking. Microsoft's page says that once
label support is on, SharePoint and OneDrive process encrypted files for
co-authoring, eDiscovery, data loss prevention, search and Office for the web.
Anthropic's guidance for its own connector is the same
([Anthropic's article](https://support.claude.com/en/articles/18549037)):
"Don't rely on the encryption alone to keep the content from Claude." Block
every encrypting label that should stay away from agents.

**Not yet confirmed against a live tenant.** None of the four behaviours above
is documented for Graph. To confirm on an instance, label a test file and a
test message with an encrypting label that is not blocked, then call
`read_onedrive_file` (record what the bytes are: base64 beginning `0M8R4KGx`
is an OLE compound file, which for an Office file means the encrypted package,
and readable Open XML would mean Graph decrypted it),
`search_sharepoint` and the REST search route on a phrase from the file (look
at whether `summary` carries the phrase), and `read_message` (look at whether
`body` is readable). Then block the label and check that all three are refused
and audited. Also call `read_onedrive_file` on an unlabelled legacy `.doc` or
`.xls` with a label blocked: if `extractSensitivityLabels` errors for legacy
formats rather than returning an empty list, fail-closed refuses every legacy
Office file while a label is blocked, and that belongs in this doc. Record what
you find here.

## What it does not cover

- **File names in listings while Microsoft hasn't registered a label.** A
  folder listing drops a file whose label Microsoft reports, and lists one it
  reports no label for, by name, size and date, without reading its bytes
  ([above](#a-label-microsoft-hasnt-registered-yet)).
- **Containers in listings.** Folder names in `list_onedrive` and
  `list_folders`, calendar names in `list_calendars` and mail folder names are
  listed: they carry no file label. A link attachment (`referenceAttachment`) is
  listed by name; the cloud file it points to is checked when it is read.
- **Writes and moves.** Overwriting, moving, renaming or deleting a labelled file
  or message is not refused. Read-only mode and the deny lists are the controls
  for that. The exception is `move_event`: it moves an event by copying it, and
  the copy would come out unlabelled, so a blocked event is refused rather than
  laundered into one `get_event` would return.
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
- Tests: `sensitivityLabels.test.ts`, `sensitivityLabelEnforcement.test.ts`
