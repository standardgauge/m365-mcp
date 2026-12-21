import { TableClient, TableServiceClient } from '@azure/data-tables';
import type { TokenCredential } from '@azure/core-auth';
import { CachedTokenCredential, ContainerAppManagedIdentityCredential } from './managedIdentity.js';
import { isSyncMode, isSyncReadOnlyTable, isSyncTable, SyncTableReadOnly, SyncTableRefused } from './syncTables.js';

/**
 * One place that decides how the server reaches Table Storage.
 *
 *   AZURE_STORAGE_TABLE_ENDPOINT      https://<account>.table.core.windows.net
 *   AZURE_STORAGE_IDENTITY_CLIENT_ID  client id of the user-assigned identity
 *                                     that holds a data role on the account;
 *                                     unset uses the system-assigned identity
 *   AZURE_STORAGE_CONNECTION_STRING   account-key connection string
 *
 * The endpoint wins when set: requests carry an Entra token for the app's
 * managed identity, so no storage key exists anywhere in the deployment and the
 * account can run with shared-key access disabled. This is what infra/ deploys.
 * The connection string is the fallback for local development (Azurite) and
 * for an instance whose infra predates the endpoint. With neither set, the
 * Azurite emulator is assumed.
 *
 * In the sync copy (MCP_RUN_MODE=sync) the identity holds roles on single
 * tables only, so a table not on the sync list (syncTables.ts) is refused
 * before a client is built, the service client is refused outright, and
 * createTable sends nothing: the template creates the sync tables, and a
 * table-scoped role would answer 403 to it. A table the identity only reads
 * gets a client whose writes are refused before they are sent, so the code
 * holds the same line as the role (the sync loop's off switch is one).
 */

export const AZURITE_CONNECTION_STRING = 'UseDevelopmentStorage=true';

let credential: TokenCredential | null = null;

function storageCredential(): TokenCredential {
  if (!credential) {
    const clientId = process.env.AZURE_STORAGE_IDENTITY_CLIENT_ID?.trim() || undefined;
    credential = new CachedTokenCredential(new ContainerAppManagedIdentityCredential(clientId));
  }
  return credential;
}

function tableEndpoint(): string | undefined {
  return process.env.AZURE_STORAGE_TABLE_ENDPOINT?.trim().replace(/\/+$/, '') || undefined;
}

function connectionString(): string {
  return process.env.AZURE_STORAGE_CONNECTION_STRING ?? AZURITE_CONNECTION_STRING;
}

function insecureAllowed(conn: string): boolean {
  // Azurite uses HTTP; the SDK rejects plain-HTTP endpoints unless this flag is set.
  return conn === AZURITE_CONNECTION_STRING || conn.includes('DefaultEndpointsProtocol=http;');
}

/** True when an Azure storage account is configured, by endpoint or connection string. */
export function isStorageConfigured(): boolean {
  return Boolean(tableEndpoint() || process.env.AZURE_STORAGE_CONNECTION_STRING);
}

export function getTableClient(tableName: string): TableClient {
  const sync = isSyncMode();
  if (sync && !isSyncTable(tableName)) throw new SyncTableRefused(tableName);
  const endpoint = tableEndpoint();
  const conn = connectionString();
  const client = endpoint
    ? new TableClient(endpoint, tableName, storageCredential())
    : TableClient.fromConnectionString(conn, tableName, { allowInsecureConnection: insecureAllowed(conn) });
  if (sync) {
    // The callers treat a resolved createTable as "the table is there", which
    // in sync mode the template guarantees.
    client.createTable = () => Promise.resolve();
    if (isSyncReadOnlyTable(tableName)) {
      const refuse = (): Promise<never> => Promise.reject(new SyncTableReadOnly(tableName));
      client.createEntity = refuse;
      client.upsertEntity = refuse;
      client.updateEntity = refuse;
      client.deleteEntity = refuse;
      client.submitTransaction = refuse;
      client.deleteTable = refuse;
      client.setAccessPolicy = refuse;
    }
  }
  return client;
}

/** Account-wide operations. Refused in the sync copy, whose roles are on single tables. */
export function getTableServiceClient(): TableServiceClient {
  if (isSyncMode()) throw new SyncTableRefused('(every table, through the service client)');
  const endpoint = tableEndpoint();
  if (endpoint) return new TableServiceClient(endpoint, storageCredential());
  const conn = connectionString();
  return TableServiceClient.fromConnectionString(conn, { allowInsecureConnection: insecureAllowed(conn) });
}

/**
 * The credential storage requests carry when the endpoint is set. The settings
 * snapshot store (settingsSnapshotStore.ts) reuses it for Blob Storage: one
 * token audience, https://storage.azure.com, covers tables and blobs.
 */
export function getStorageCredential(): TokenCredential {
  return storageCredential();
}

/**
 * Replace the credential, for the restore command run from a workstation where
 * no managed identity exists. The command passes a token the operator obtained
 * with `az account get-access-token --resource https://storage.azure.com/`.
 * The server never calls this.
 */
export function setStorageCredential(next: TokenCredential): void {
  credential = next;
}

/** Test seam: forget the cached credential so env changes take effect. */
export function __resetStorageClientForTests(): void {
  credential = null;
}
