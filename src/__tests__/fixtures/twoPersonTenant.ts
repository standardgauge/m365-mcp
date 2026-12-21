/**
 * A small Microsoft 365 tenant for the two-person access test
 * (searchByMeaningAccess.test.ts), with a fake Graph that enforces who may open
 * what on every request.
 *
 * Each Graph client is bound to an access token, and the token alone decides
 * who is asking: there is no way to ask "as" someone without their token. A
 * request is checked against the tenant as it is at that moment, so access
 * removed between two requests of the same read is refused on the second.
 *
 * What the fake enforces:
 *
 *   - mail: `/me/...` is the token's own mailbox and nothing else. Another
 *     person's message id is not found;
 *   - sites: a site opens for its members;
 *   - files: a file opens for the site's members, unless its folder has its
 *     own readers (a confidential folder), and also for anyone it was shared
 *     with directly. Metadata and download are checked separately;
 *   - search: `/search/query` and mail search return only what the caller can
 *     open, as Graph's security trimming does;
 *   - list items: a list's items come back only to the site's members, and an
 *     item with its own readers only to them, as item-level permissions do.
 *
 * It also lets a test make a request hang until it is cancelled, run a hook
 * before any request (to remove access partway through a read), and add a
 * random delay to every request so that two people's calls interleave.
 */

import { Readable } from 'node:stream';
import { GraphError } from '@microsoft/microsoft-graph-client';

export interface Person {
  id: string;
  email: string;
  name: string;
}

export interface Message {
  id: string;
  owner: string;
  folderId: string;
  subject: string;
  from: string;
  receivedDateTime: string;
  body: string;
}

export interface SiteFile {
  id: string;
  site: string;
  drive: string;
  /** The folder's path inside the drive, e.g. `/Confidential`. */
  folder: string;
  name: string;
  content: string;
  modified: string;
  /** The folder's own readers, replacing the site's members. Unset: the site's members. */
  folderReaders?: Set<string>;
  /** People it was shared with directly, on top of whoever else can open it. */
  sharedWith: Set<string>;
}

export interface ListItem {
  site: string;
  list: string;
  id: string;
  fields: Record<string, unknown>;
  /** The item's own readers, replacing the site's members. Unset: the site's members. */
  readers?: Set<string>;
}

export interface Site {
  id: string;
  members: Set<string>;
}

export interface GraphRequest {
  person: string | null;
  method: 'GET' | 'POST' | 'STREAM';
  path: string;
}

type Chain = Record<string, unknown>;

const graphError = (status: number, code: string) => Object.assign(new GraphError(status, code), { code });

const tokenOf = (personId: string): string => `access-token-for-${personId}`;

/** The words of a text, lower case: letters, digits and hyphens. */
function words(text: string): Set<string> {
  return new Set((text.toLowerCase().match(/[\p{L}\p{N}-]+/gu) ?? []).filter((w) => w.length > 1));
}

export class TwoPersonTenant {
  readonly people = new Map<string, Person>();
  readonly folders = new Map<string, { owner: string; name: string }>();
  readonly messages = new Map<string, Message>();
  readonly sites = new Map<string, Site>();
  readonly files = new Map<string, SiteFile>();
  readonly listItems: ListItem[] = [];
  /** Every request, in order, with the person whose token made it. */
  readonly requests: GraphRequest[] = [];
  /** Item ids (message or file) whose reads hang until they are cancelled. */
  readonly hanging = new Set<string>();
  /** Runs before every request, with the person asking and the path. */
  beforeRequest: ((person: string, method: GraphRequest['method'], path: string) => void) | null = null;
  /** Most milliseconds of random delay before each request answers. Zero for none. */
  jitterMs = 0;

  addPerson(p: Person): Person {
    this.people.set(p.id, p);
    return p;
  }

  addFolder(owner: string, id: string, name: string): void {
    this.folders.set(id, { owner, name });
  }

  addMessage(m: Message): Message {
    this.messages.set(m.id, m);
    return m;
  }

  addSite(id: string, members: string[]): Site {
    const site = { id, members: new Set(members) };
    this.sites.set(id, site);
    return site;
  }

  addFile(f: Omit<SiteFile, 'sharedWith' | 'folderReaders'> & { folderReaders?: string[]; sharedWith?: string[] }): SiteFile {
    const file: SiteFile = {
      ...f,
      folderReaders: f.folderReaders ? new Set(f.folderReaders) : undefined,
      sharedWith: new Set(f.sharedWith ?? []),
    };
    this.files.set(file.id, file);
    return file;
  }

  addListItem(item: Omit<ListItem, 'readers'> & { readers?: string[] }): ListItem {
    const entry: ListItem = { ...item, readers: item.readers ? new Set(item.readers) : undefined };
    this.listItems.push(entry);
    return entry;
  }

  canOpenListItem(person: string, item: ListItem): boolean {
    return item.readers ? item.readers.has(person) : this.canOpenSite(person, item.site);
  }

  /** The access token a person's sign-in gives the server. */
  tokenFor(personId: string): string {
    return tokenOf(personId);
  }

  canOpenSite(person: string, siteId: string): boolean {
    return this.sites.get(siteId)?.members.has(person) ?? false;
  }

  canOpenFile(person: string, file: SiteFile): boolean {
    if (file.sharedWith.has(person)) return true;
    if (file.folderReaders) return file.folderReaders.has(person);
    return this.canOpenSite(person, file.site);
  }

  /** Everything the person may open, as ids. */
  visibleTo(person: string): Set<string> {
    const out = new Set<string>();
    for (const m of this.messages.values()) if (m.owner === person) out.add(m.id);
    for (const f of this.files.values()) if (this.canOpenFile(person, f)) out.add(f.id);
    return out;
  }

  /** A Graph client bound to one access token, as createGraphClient(token) gives the server. */
  client(token: string): { api(path: string): Chain } {
    const person = [...this.people.keys()].find((id) => tokenOf(id) === token) ?? null;
    return { api: (path: string) => this.request(person, path) };
  }

  private async delay(): Promise<void> {
    if (this.jitterMs <= 0) return;
    await new Promise((resolve) => setTimeout(resolve, Math.floor(Math.random() * this.jitterMs)));
  }

  /** A request whose item is set to hang never answers until its signal aborts. */
  private hangIfSet(path: string, signal: AbortSignal | undefined): Promise<never> | null {
    const id = /\/(?:messages|items)\/([^/?]+)/.exec(path)?.[1];
    if (!id || !this.hanging.has(id)) return null;
    return new Promise<never>((_, reject) => {
      if (signal?.aborted) reject(signal.reason);
      signal?.addEventListener('abort', () => reject(signal.reason ?? new Error('aborted')), { once: true });
    });
  }

  private request(person: string | null, path: string): Chain {
    let signal: AbortSignal | undefined;
    const args: string[] = [];
    const chain: Chain = {};
    // Every OData builder method returns the chain; the arguments are kept for mail search.
    for (const m of ['select', 'expand', 'top', 'filter', 'search', 'orderby', 'header', 'headers', 'count', 'query', 'skip', 'responseType']) {
      chain[m] = (...a: unknown[]) => {
        for (const v of a) {
          if (typeof v !== 'string') continue;
          // $search arrives URL-encoded.
          try {
            args.push(decodeURIComponent(v));
          } catch {
            args.push(v);
          }
        }
        return chain;
      };
    }
    chain.option = (key: string, value: unknown) => {
      if (key === 'signal') signal = value as AbortSignal;
      return chain;
    };
    const begin = async (method: GraphRequest['method']): Promise<string> => {
      this.requests.push({ person, method, path });
      if (!person) throw graphError(401, 'InvalidAuthenticationToken');
      this.beforeRequest?.(person, method, path);
      await this.delay();
      signal?.throwIfAborted();
      const hang = this.hangIfSet(path, signal);
      if (hang) await hang;
      return person;
    };
    chain.get = async () => this.get(await begin('GET'), path, args);
    chain.post = async (body: unknown) => this.post(await begin('POST'), path, body);
    chain.getStream = async () => this.stream(await begin('STREAM'), path);
    return chain;
  }

  private get(person: string, path: string, args: string[]): unknown {
    let m = /^\/me\/messages\/([^/?]+)$/.exec(path);
    if (m) {
      const msg = this.messages.get(m[1]);
      if (!msg || msg.owner !== person) throw graphError(404, 'ErrorItemNotFound');
      return {
        id: msg.id, parentFolderId: msg.folderId, subject: msg.subject, from: { emailAddress: { address: msg.from } },
        receivedDateTime: msg.receivedDateTime, conversationId: `conv-${msg.id}`, webLink: `https://outlook.example.com/mail/${msg.id}`,
        body: { contentType: 'text', content: msg.body },
      };
    }
    m = /^\/me\/mailFolders\/([^/?]+)$/.exec(path);
    if (m) {
      const folder = this.folders.get(m[1]);
      if (!folder || folder.owner !== person) throw graphError(404, 'ErrorItemNotFound');
      return { displayName: folder.name };
    }
    if (/^\/me\/(mailFolders\/[^/]+\/)?messages$/.test(path)) {
      // Mail search: the caller's own messages sharing a word with the query, whatever form the query took.
      const wanted = words(args.join(' '));
      const own = [...this.messages.values()].filter((msg) => msg.owner === person);
      const hits = own.filter((msg) => [...words(`${msg.subject} ${msg.body} ${msg.from}`)].some((w) => wanted.has(w)));
      return {
        value: hits.map((msg) => ({
          id: msg.id, subject: msg.subject, from: { emailAddress: { address: msg.from } }, receivedDateTime: msg.receivedDateTime,
          bodyPreview: msg.body.slice(0, 100), parentFolderId: msg.folderId,
        })),
      };
    }
    m = /^\/sites\/([^/?]+)$/.exec(path);
    if (m) {
      if (!this.sites.has(m[1])) throw graphError(404, 'itemNotFound');
      if (!this.canOpenSite(person, m[1])) throw graphError(403, 'accessDenied');
      return { id: m[1] };
    }
    m = /^\/sites\/([^/]+)\/lists\/([^/]+)\/items$/.exec(path);
    if (m) {
      const site = decodeURIComponent(m[1]);
      const list = decodeURIComponent(m[2]);
      if (!this.sites.has(site)) throw graphError(404, 'itemNotFound');
      if (!this.canOpenSite(person, site)) throw graphError(403, 'accessDenied');
      const value = this.listItems
        .filter((i) => i.site === site && i.list === list && this.canOpenListItem(person, i))
        .map((i) => ({ id: i.id, fields: { ...i.fields } }));
      return { value };
    }
    m = /^\/sites\/([^/]+)\/drives\/([^/]+)\/items\/([^/?]+)$/.exec(path);
    if (m) {
      const f = this.openFile(person, m[1], m[2], m[3]);
      return {
        id: f.id, name: f.name, size: Buffer.byteLength(f.content), file: { mimeType: 'text/plain' },
        parentReference: { driveId: f.drive, path: `/drives/${f.drive}/root:${f.folder}` },
        webUrl: `https://fabrikam.sharepoint.com/sites/${f.site}${f.folder}/${f.name}`, lastModifiedDateTime: f.modified,
        lastModifiedBy: { user: { displayName: 'Pat Doe' } },
      };
    }
    throw new Error(`unscripted GET ${path}`);
  }

  private post(person: string, path: string, body: unknown): unknown {
    if (path === '/search/query') {
      const queryString = (body as { requests?: Array<{ query?: { queryString?: string } }> })?.requests?.[0]?.query?.queryString ?? '';
      const wanted = words(queryString.replace(/\bOR\b/g, ' '));
      const hits = [...this.files.values()]
        .filter((f) => this.canOpenFile(person, f))
        .filter((f) => [...words(`${f.name} ${f.content}`)].some((w) => wanted.has(w)))
        .map((f) => ({ resource: { id: f.id, parentReference: { siteId: f.site, driveId: f.drive } } }));
      return { value: [{ hitsContainers: [{ hits }] }] };
    }
    throw new Error(`unscripted POST ${path}`);
  }

  private stream(person: string, path: string): Readable {
    const m = /^\/sites\/([^/]+)\/drives\/([^/]+)\/items\/([^/]+)\/content$/.exec(path);
    if (!m) throw new Error(`unscripted download ${path}`);
    const f = this.openFile(person, m[1], m[2], m[3]);
    return Readable.from([Buffer.from(f.content)]);
  }

  private openFile(person: string, site: string, drive: string, id: string): SiteFile {
    const f = this.files.get(id);
    if (!f || f.site !== site || f.drive !== drive) throw graphError(404, 'itemNotFound');
    if (!this.canOpenFile(person, f)) throw graphError(this.canOpenSite(person, site) ? 403 : 404, this.canOpenSite(person, site) ? 'accessDenied' : 'itemNotFound');
    return f;
  }
}
