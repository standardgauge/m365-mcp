import { createHmac, randomBytes } from 'crypto';
import { deriveFromHmacKey } from '../credentialCrypto.js';
import { getTableClient } from '../storageClient.js';
import { grantTenant } from '../indexGrants/config.js';
import {
  CHANGE_ACTIONS,
  DEFAULT_SECRET_DAYS,
  isChangeAction,
  MAX_SECRET_DAYS,
  type ChangeAction,
} from './config.js';

/**
 * The credentials other systems call the webhook with (docs/index-changes.md,
 * "Credentials"), in table `IndexChangeSystems`.
 *
 * An administrator issues one per system, and each names what it may ask:
 *
 *  - the actions, any of `check`, `rebuild` and `stop`;
 *  - the mailboxes, either any person's or a list of people by object id;
 *  - the sites, by id. A site must be named; there is no "any site".
 *
 * No credential names the whole firm, and nothing here searches, reads or
 * opts anyone in: a credential reaches only the webhook's two routes.
 *
 * A system proves it holds a credential one of two ways:
 *
 *  - `entra`: a Microsoft workload's own app-only token, from its managed
 *    identity or app registration, naming that identity's object id.
 *  - `secret`: every request signed with HMAC-SHA256 under a secret that
 *    expires. The secret is derived from the session HMAC key, the
 *    credential's id and a random salt kept on the row, so it is never stored
 *    and is shown once, when it is issued. Rotating MCP_SESSION_HMAC_KEY
 *    invalidates every secret with it; issue new ones after a rotation.
 *
 * Revoking marks the row; a revoked credential is refused from the next call.
 *
 * One live credential per Entra identity is held by the table, not by a read
 * before the write: each identity has a reservation row, `entra_<object id>`,
 * naming the credential that holds it. The reservation and the credential are
 * written in one entity group transaction, so two administrators issuing for
 * the same identity at once can't both succeed; the second's create of the
 * reservation is refused (409) and nothing of it is written. Once that
 * credential is revoked, the next issue takes the reservation over under its
 * ETag, in the same transaction as its own row, so two takeovers race the
 * same way (412) and one wins.
 *
 * Authentication honours the reservation too: while it names a live
 * credential, only that credential authenticates. A revision that predates
 * reservations, still serving during a deployment, can write a row the
 * transaction doesn't collide with; that row is listed, and refuses further
 * issues, but never authenticates in the holder's place.
 */

const TABLE = 'IndexChangeSystems';
const SECRET_PURPOSE = 'index-changes-system-secret';
const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const SYSTEM_ID = /^sys_[A-Za-z0-9_-]{16,64}$/;
const RESERVATION_PREFIX = 'entra_';
/** How many times an issue reads a changed reservation again before giving up. */
const RESERVE_ATTEMPTS = 3;
const DAY_MS = 24 * 60 * 60 * 1000;

/** At most this many people may be named on one credential. More than that, use `any`. */
export const MAX_NAMED_MAILBOXES = 500;
/** At most this many sites may be named on one credential. */
export const MAX_NAMED_SITES = 200;

export interface SystemLimits {
  actions: ChangeAction[];
  /** `any` person's mailbox, or these people's only. An empty list is none. */
  mailboxes: 'any' | string[];
  sites: string[];
}

export type SystemAuth = { kind: 'entra'; objectId: string } | { kind: 'secret'; expiresAt: string };

export interface SystemCredential {
  systemId: string;
  name: string;
  limits: SystemLimits;
  auth: SystemAuth;
  createdAt: string;
  createdBy: string;
  revokedAt: string | null;
}

interface SystemEntity {
  partitionKey: string;
  rowKey: string;
  [k: string]: unknown;
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

let tableReady = false;

async function table() {
  const client = getTableClient(TABLE);
  if (!tableReady) {
    try {
      await client.createTable();
    } catch (err) {
      if (statusOf(err) !== 409) throw err;
    }
    tableReady = true;
  }
  return client;
}

export function resetSystemsForTests(): void {
  tableReady = false;
}

export function isSystemId(v: unknown): v is string {
  return typeof v === 'string' && SYSTEM_ID.test(v);
}

function parseJson(v: unknown): unknown {
  if (typeof v !== 'string') return null;
  try {
    return JSON.parse(v) as unknown;
  } catch {
    return null;
  }
}

/** Read and check limits an administrator sent, or stored ones. Null when they don't fit. */
export function parseLimits(raw: unknown): SystemLimits | null {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) return null;
  const r = raw as Record<string, unknown>;
  if (!Array.isArray(r.actions) || r.actions.length === 0 || !r.actions.every(isChangeAction)) return null;
  const actions = CHANGE_ACTIONS.filter((a) => (r.actions as unknown[]).includes(a));
  let mailboxes: SystemLimits['mailboxes'];
  if (r.mailboxes === 'any') mailboxes = 'any';
  else if (Array.isArray(r.mailboxes) && r.mailboxes.length <= MAX_NAMED_MAILBOXES && r.mailboxes.every((m) => typeof m === 'string' && OBJECT_ID.test(m.toLowerCase()))) {
    mailboxes = [...new Set((r.mailboxes as string[]).map((m) => m.toLowerCase()))];
  } else return null;
  if (!Array.isArray(r.sites) || r.sites.length > MAX_NAMED_SITES || !r.sites.every((s) => typeof s === 'string' && s.length > 0 && s.length <= 512)) return null;
  const sites = [...new Set(r.sites as string[])];
  if (mailboxes !== 'any' && mailboxes.length === 0 && sites.length === 0) return null;
  return { actions, mailboxes, sites };
}

function viewOf(e: SystemEntity): SystemCredential | null {
  const limits = parseLimits(parseJson(e.limits));
  if (!limits || typeof e.systemId !== 'string' || typeof e.name !== 'string') return null;
  let auth: SystemAuth;
  if (e.authKind === 'entra' && typeof e.objectId === 'string' && OBJECT_ID.test(e.objectId)) auth = { kind: 'entra', objectId: e.objectId };
  else if (e.authKind === 'secret' && typeof e.expiresAt === 'string' && !Number.isNaN(Date.parse(e.expiresAt)) && typeof e.salt === 'string') auth = { kind: 'secret', expiresAt: e.expiresAt };
  else return null;
  return {
    systemId: e.systemId,
    name: e.name,
    limits,
    auth,
    createdAt: String(e.createdAt ?? ''),
    createdBy: String(e.createdBy ?? ''),
    revokedAt: typeof e.revokedAt === 'string' && e.revokedAt !== '' ? e.revokedAt : null,
  };
}

/** The signing secret for a credential: derived, never stored. */
function secretFor(systemId: string, salt: string): string {
  return createHmac('sha256', deriveFromHmacKey(SECRET_PURPOSE)).update(`${systemId}\n${salt}`, 'utf8').digest('base64url');
}

export interface IssueInput {
  tenantId?: string;
  name: unknown;
  limits: unknown;
  auth: unknown;
  createdBy: string;
  now?: number;
}

/**
 * Issue a credential. Answers it, and for `secret` the secret itself, which
 * is never shown again. Null when the input doesn't fit: a name, limits that
 * parse, and either an Entra object id or a secret of 1 to 365 days.
 */
export async function issueSystem(input: IssueInput): Promise<{ system: SystemCredential; secret: string | null } | null> {
  const tenantId = grantTenant(input.tenantId);
  const now = input.now ?? Date.now();
  if (typeof input.name !== 'string' || input.name.trim().length === 0 || input.name.length > 100) return null;
  const limits = parseLimits(input.limits);
  if (!limits) return null;
  const a = typeof input.auth === 'object' && input.auth !== null ? (input.auth as Record<string, unknown>) : null;
  if (!a) return null;
  const systemId = `sys_${randomBytes(18).toString('base64url')}`;
  const base = {
    partitionKey: tenantId,
    rowKey: systemId,
    systemId,
    name: input.name.trim(),
    limits: JSON.stringify(limits),
    createdAt: new Date(now).toISOString(),
    createdBy: input.createdBy,
    revokedAt: '',
  };
  let entity: SystemEntity;
  let secret: string | null = null;
  if (a.kind === 'entra' && typeof a.objectId === 'string' && OBJECT_ID.test(a.objectId.toLowerCase())) {
    // One live credential per identity, so a token always names exactly one.
    // This read only refuses early, and catches rows issued before
    // reservations, including two left live by the race they replace; the
    // reservation is what holds it. Any live match refuses, not only one.
    if ((await liveSystemsForObjectId(tenantId, a.objectId)).length > 0) return null;
    entity = { ...base, authKind: 'entra', objectId: a.objectId.toLowerCase() };
    if (!(await createReserved(tenantId, entity))) return null;
    const system = viewOf(entity);
    if (!system) throw new Error('issued credential could not be read back');
    return { system, secret: null };
  } else if (a.kind === 'secret') {
    const days = a.days === undefined ? DEFAULT_SECRET_DAYS : a.days;
    if (typeof days !== 'number' || !Number.isSafeInteger(days) || days < 1 || days > MAX_SECRET_DAYS) return null;
    const salt = randomBytes(16).toString('base64url');
    entity = { ...base, authKind: 'secret', salt, expiresAt: new Date(now + days * DAY_MS).toISOString() };
    secret = secretFor(systemId, salt);
  } else return null;
  await (await table()).createEntity(entity);
  const system = viewOf(entity);
  if (!system) throw new Error('issued credential could not be read back');
  return { system, secret };
}

/**
 * Write an Entra credential with its identity's reservation, in one
 * transaction. False when another live credential holds the identity.
 */
async function createReserved(tenantId: string, entity: SystemEntity): Promise<boolean> {
  const client = await table();
  const rowKey = `${RESERVATION_PREFIX}${entity.objectId as string}`;
  const reservation = { partitionKey: tenantId, rowKey, systemId: entity.systemId as string };
  for (let attempt = 0; attempt < RESERVE_ATTEMPTS; attempt++) {
    let held: SystemEntity | null = null;
    try {
      held = (await client.getEntity<SystemEntity>(tenantId, rowKey)) as SystemEntity;
    } catch (err) {
      if (statusOf(err) !== 404) throw err;
    }
    if (held && typeof held.systemId === 'string') {
      const holder = isSystemId(held.systemId) ? await loadSystem(tenantId, held.systemId) : null;
      if (holder && holder.system.revokedAt === null) return false;
    }
    try {
      await client.submitTransaction(
        held
          ? [['update', reservation, 'Replace', { etag: held.etag as string }], ['create', entity]]
          : [['create', reservation], ['create', entity]],
      );
      return true;
    } catch (err) {
      // Someone else reserved or took over the identity since the read: read it again.
      const status = statusOf(err);
      if (status !== 409 && status !== 412) throw err;
    }
  }
  return false;
}

/** Every credential for the tenant, revoked ones included, newest first. Never a secret. */
export async function listSystems(tenantIdIn?: string): Promise<SystemCredential[]> {
  const tenantId = grantTenant(tenantIdIn);
  const out: SystemCredential[] = [];
  for await (const e of (await table()).listEntities<SystemEntity>({ queryOptions: { filter: `PartitionKey eq '${tenantId.replace(/'/g, "''")}'` } })) {
    if (!isSystemId(e.rowKey)) continue; // a reservation
    const v = viewOf(e as SystemEntity);
    if (v) out.push(v);
  }
  return out.sort((x, y) => y.createdAt.localeCompare(x.createdAt));
}

/** Revoke a credential. False when there is none by that id. */
export async function revokeSystem(tenantIdIn: string | undefined, systemId: string, now: number = Date.now()): Promise<boolean> {
  const tenantId = grantTenant(tenantIdIn);
  if (!isSystemId(systemId)) return false;
  try {
    await (await table()).updateEntity({ partitionKey: tenantId, rowKey: systemId, revokedAt: new Date(now).toISOString() }, 'Merge');
    return true;
  } catch (err) {
    if (statusOf(err) === 404) return false;
    throw err;
  }
}

/** A credential and, for `secret`, its signing secret. Null when there is none or its row can't be read. */
export async function loadSystem(tenantIdIn: string | undefined, systemId: string): Promise<{ system: SystemCredential; secret: string | null } | null> {
  const tenantId = grantTenant(tenantIdIn);
  if (!isSystemId(systemId)) return null;
  let e: SystemEntity;
  try {
    e = (await (await table()).getEntity<SystemEntity>(tenantId, systemId)) as SystemEntity;
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
  const system = viewOf(e);
  if (!system) return null;
  return { system, secret: system.auth.kind === 'secret' ? secretFor(systemId, e.salt as string) : null };
}

/** Every live credential issued to an Entra object id. More than one only for rows issued before reservations. */
async function liveSystemsForObjectId(tenantIdIn: string | undefined, objectId: string): Promise<SystemCredential[]> {
  const id = objectId.toLowerCase();
  return (await listSystems(tenantIdIn)).filter((s) => s.revokedAt === null && s.auth.kind === 'entra' && s.auth.objectId === id);
}

/** The live credential an identity's reservation names, or null when there is none or it is revoked. */
async function reservedHolder(tenantId: string, objectId: string): Promise<SystemCredential | null> {
  let held: SystemEntity;
  try {
    held = (await (await table()).getEntity<SystemEntity>(tenantId, `${RESERVATION_PREFIX}${objectId}`)) as SystemEntity;
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
  if (!isSystemId(held.systemId)) return null;
  const holder = (await loadSystem(tenantId, held.systemId))?.system ?? null;
  if (!holder || holder.revokedAt !== null || holder.auth.kind !== 'entra' || holder.auth.objectId !== objectId) return null;
  return holder;
}

/**
 * The credential an Entra token's object id belongs to, or null.
 *
 * When the identity's reservation names a live credential, that one and no
 * other: a row written without the reservation can't make the identity
 * ambiguous or take it over. That fences the revision a deployment replaces,
 * which still issues random rows with no reservation and can land one after a
 * new issue's check. With no live holder, only rows from before
 * reservations can match, and more than one live match is none: ambiguous.
 */
export async function systemForObjectId(tenantIdIn: string | undefined, objectId: string): Promise<SystemCredential | null> {
  const tenantId = grantTenant(tenantIdIn);
  const id = objectId.toLowerCase();
  const holder = await reservedHolder(tenantId, id);
  if (holder) return holder;
  const matches = await liveSystemsForObjectId(tenantId, id);
  return matches.length === 1 ? matches[0] : null;
}
