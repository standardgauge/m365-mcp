import { logAccess } from '../auditLog.js';
import type { UserSession } from '../tokenCache.js';
import { GrantRefused } from '../indexGrants/config.js';
import type { OptInTarget } from '../indexConsole/indexCalls.js';
import { indexChangesEnabled } from './config.js';
import { heldPartitions } from './rebuildCap.js';
import { issueSystem, listSystems, revokeSystem, type SystemCredential } from './systems.js';

/**
 * The administrator's side of the webhook (docs/index-changes.md): issuing
 * and revoking each system's credential, and seeing which partitions the
 * rebuild cap holds. Reached only through the admin console's routes, which
 * take a Global Administrator's console session.
 */

function requireChangesEnabled(): void {
  if (!indexChangesEnabled()) throw new GrantRefused('disabled', 'the index changes webhook is off on this instance');
}

export interface SystemsView {
  systems: SystemCredential[];
  /** Partitions the rebuild cap holds until an administrator rebuilds them from the console. Null target: a row that can't be read. */
  capped: Array<{ target: OptInTarget | null; heldAt: string | null }>;
}

export async function adminSystemsView(session: UserSession): Promise<SystemsView> {
  requireChangesEnabled();
  const [systems, capped] = await Promise.all([listSystems(session.tenantId), heldPartitions(session.tenantId)]);
  return { systems, capped };
}

/** Issue a credential. Answers it and, for a signing secret, the secret, shown this once. Null when the input doesn't fit. */
export async function adminIssueSystem(session: UserSession, body: Record<string, unknown>): Promise<{ system: SystemCredential; secret: string | null } | null> {
  requireChangesEnabled();
  const issued = await issueSystem({ tenantId: session.tenantId, name: body.name, limits: body.limits, auth: body.auth, createdBy: session.email || session.userId });
  if (issued) {
    const l = issued.system.limits;
    logAccess({
      tenantId: session.tenantId,
      userId: session.userId,
      userEmail: session.email,
      operation: 'index.system_issue',
      resource: `system:${issued.system.systemId}`,
      result: 'allowed',
      reason: `${issued.system.name}: ${l.actions.join('+')}, mailboxes ${l.mailboxes === 'any' ? 'any' : l.mailboxes.length}, sites ${l.sites.length}, ${issued.system.auth.kind}`,
      source: 'http',
    });
  }
  return issued;
}

export async function adminRevokeSystem(session: UserSession, systemId: string): Promise<boolean> {
  requireChangesEnabled();
  const revoked = await revokeSystem(session.tenantId, systemId);
  if (revoked) {
    logAccess({ tenantId: session.tenantId, userId: session.userId, userEmail: session.email, operation: 'index.system_revoke', resource: `system:${systemId}`, result: 'allowed', source: 'http' });
  }
  return revoked;
}
