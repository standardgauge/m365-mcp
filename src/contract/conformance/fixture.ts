// Synthetic people, mail, files and tags for the conformance tests. Microsoft's
// example names only; no real tenant, person or content.

import type { PartitionRef, Source } from '../schema';
import type { Fixture, FixtureItem, ItemAt } from './sides';

export const PEOPLE = {
  adele: '0b0e5a1c-0000-4000-8000-00000000000a',
  bianca: '0b0e5a1c-0000-4000-8000-00000000000b',
  reader: '0b0e5a1c-0000-4000-8000-0000000000c0',
} as const;

export const SITE = 'contoso.example.com,11111111-1111-4111-8111-111111111111,22222222-2222-4222-8222-222222222222';
export const OTHER_SITE = 'contoso.example.com,33333333-3333-4333-8333-333333333333,44444444-4444-4444-8444-444444444444';

export const INBOX = 'folder-inbox';
export const ARCHIVE = 'folder-archive';
export const DOCUMENTS = 'drive-documents';
/** A second drive of the same site. One of its items shares an id with one in DOCUMENTS. */
export const RECORDS = 'drive-records';

export const BLOCKED_LABEL = 'Highly Confidential';

function mail(itemId: string, day: number, subject: string, chunks: string[], labels: string[] = []): FixtureItem {
  return { itemId, itemDate: `2026-11-${String(day).padStart(2, '0')}T09:00:00Z`, labels, names: { subject }, chunks };
}

function file(itemId: string, day: number, title: string, chunks: string[], labels: string[] = [], columns?: string[]): FixtureItem {
  const item: FixtureItem = { itemId, itemDate: `2026-10-${String(day).padStart(2, '0')}T12:00:00Z`, labels, names: { title, path: `/Shared Documents/${title}` }, chunks };
  return columns === undefined ? item : { ...item, columns };
}

export const ITEMS = {
  renewalQuote: 'AAMkAGI2-adele-msg-001',
  lunchPlan: 'AAMkAGI2-adele-msg-002',
  identityNote: 'AAMkAGI2-adele-msg-003',
  archived: 'AAMkAGI2-adele-msg-004',
  biancaNote: 'AAMkAGI2-bianca-msg-001',
  migrationPlan: '01FABRIKAM-site-file-001',
  scopeDoc: '01FABRIKAM-site-file-002',
  budget: '01FABRIKAM-site-file-003',
  /** The same id in RECORDS as migrationPlan in DOCUMENTS: a different file. */
  retention: '01FABRIKAM-site-file-001',
} as const;

export const FIXTURE: Fixture = {
  mailboxes: [
    {
      owner: PEOPLE.adele,
      folders: [
        {
          folderId: INBOX,
          items: [
            mail(ITEMS.renewalQuote, 3, 'Fabrikam renewal quote', ['The renewal quote for Fabrikam is attached.', 'Pricing holds until March.']),
            mail(ITEMS.lunchPlan, 5, 'Lunch on Friday', ['Northwind Traders lunch is on Friday.']),
            mail(ITEMS.identityNote, 7, 'MFA rollout', ['The MFA rollout for Fabrikam starts next week.', 'Conditional Access policies follow.']),
          ],
        },
        { folderId: ARCHIVE, items: [mail(ITEMS.archived, 1, 'Old thread', ['An archived note about the Contoso pilot.'])] },
      ],
    },
    {
      owner: PEOPLE.bianca,
      folders: [{ folderId: INBOX, items: [mail(ITEMS.biancaNote, 4, 'Contoso scope', ['Bianca wrote about the Contoso scope.'])] }],
    },
  ],
  sites: [
    {
      site: SITE,
      reader: PEOPLE.reader,
      drives: [
        {
          driveId: DOCUMENTS,
          items: [
            file(ITEMS.migrationPlan, 2, 'Migration plan.docx', ['Mailbox migration plan for Contoso.', 'Cutover happens over a weekend.', 'Rollback steps follow.']),
            file(ITEMS.scopeDoc, 9, 'Signed scope.pdf', ['The signed scope covers identity work for Fabrikam.']),
            // Its library's client column names Contoso, which nothing in its title or text does.
            file(ITEMS.budget, 12, 'Budget.xlsx', ['Budget figures for the Northwind Traders project.'], [], ['  Contoso   migration ']),
          ],
        },
        {
          driveId: RECORDS,
          items: [file(ITEMS.retention, 20, 'Retention schedule.docx', ['Retention schedule for Contoso records.'])],
        },
      ],
    },
    // A site with no drive policy allows: nothing to walk.
    { site: OTHER_SITE, reader: PEOPLE.reader, drives: [] },
  ],
  tags: [
    { number: 4_210_337, name: 'Fabrikam renewal', otherNames: ['Fabrikam'], type: 'deal', description: 'The Fabrikam renewal.', visibleTo: 'everyone' },
    { number: 7_310_021, name: 'Contoso migration', otherNames: ['Contoso'], type: 'client', description: 'Contoso work.', visibleTo: [PEOPLE.bianca, PEOPLE.reader] },
  ],
};

/** Each fixture item by grant, source and id, for the harness. */
const ADELE: PartitionRef = { kind: 'mailbox', owner: PEOPLE.adele };
const BIANCA: PartitionRef = { kind: 'mailbox', owner: PEOPLE.bianca };
const SITE_GRANT: PartitionRef = { kind: 'site', site: SITE };
const folder = (folderId: string): Source => ({ kind: 'mail_folder', folderId });
const drive = (driveId: string): Source => ({ kind: 'drive', driveId });

export const AT = {
  renewalQuote: { grant: ADELE, source: folder(INBOX), itemId: ITEMS.renewalQuote },
  lunchPlan: { grant: ADELE, source: folder(INBOX), itemId: ITEMS.lunchPlan },
  identityNote: { grant: ADELE, source: folder(INBOX), itemId: ITEMS.identityNote },
  archived: { grant: ADELE, source: folder(ARCHIVE), itemId: ITEMS.archived },
  biancaNote: { grant: BIANCA, source: folder(INBOX), itemId: ITEMS.biancaNote },
  migrationPlan: { grant: SITE_GRANT, source: drive(DOCUMENTS), itemId: ITEMS.migrationPlan },
  scopeDoc: { grant: SITE_GRANT, source: drive(DOCUMENTS), itemId: ITEMS.scopeDoc },
  budget: { grant: SITE_GRANT, source: drive(DOCUMENTS), itemId: ITEMS.budget },
  retention: { grant: SITE_GRANT, source: drive(RECORDS), itemId: ITEMS.retention },
} as const satisfies Record<keyof typeof ITEMS, ItemAt>;
