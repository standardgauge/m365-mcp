/**
 * Settings backup alert invariant.
 *
 * infra/settings-backup.bicep raises an alert when no snapshot has been stored
 * for a few hours (docs/settings-backup.md, Knowing it works). It must fire
 * when the app writes nothing at all, so it reads the storage account's own
 * write log, never the app's audit table, and it must clear on its own.
 */
import { readFileSync } from 'fs';
import { join } from 'path';

const src = readFileSync(join(__dirname, '..', '..', 'infra', 'settings-backup.bicep'), 'utf8');

function resourceBlock(name: string): string {
  const start = src.search(new RegExp(`^(resource|module) ${name} `, 'm'));
  expect(start).toBeGreaterThanOrEqual(0);
  const next = src.slice(start + 1).search(/^(resource|module|output) /m);
  return next < 0 ? src.slice(start) : src.slice(start, start + 1 + next);
}

describe('settings backup stale-snapshot alert', () => {
  const alert = resourceBlock('staleSnapshotAlert');
  const logs = resourceBlock('snapshotWriteLogs');

  it('sends the snapshot account write log to the workspace', () => {
    expect(logs).toMatch(/scope: blobService/);
    expect(logs).toMatch(/workspaceId: logAnalyticsWorkspaceId/);
    expect(logs).toMatch(/category: 'StorageWrite'\s*\n\s*enabled: true/);
  });

  it('writes to the StorageBlobLogs table the alert reads, not AzureDiagnostics', () => {
    expect(logs).toMatch(/^\s*logAnalyticsDestinationType: 'Dedicated'$/m);
  });

  const query = (src.match(/^var staleSnapshotQuery = '(.*)'$/m) ?? [])[1] ?? '';

  it('reads the storage write log, not the app audit table', () => {
    expect(alert).toMatch(/query: staleSnapshotQuery$/m);
    expect(query).toMatch(/^StorageBlobLogs \| where /);
    expect(query).toMatch(/OperationName == "PutBlob"/);
    expect(query).not.toMatch(/M365McpAudit_CL/);
  });

  it('declares StorageBlobLogs before the rule, so it evaluates before the first row', () => {
    // A query naming a missing table fails to evaluate and never fires. The
    // table is declared ahead of the rule instead, because Azure Monitor
    // refuses union (and search) in a single-workspace log alert rule.
    expect(query).not.toMatch(/\bunion\b|\bsearch\b/);
    const table = resourceBlock('storageBlobLogsTable');
    expect(table).toMatch(/^module storageBlobLogsTable 'storage-blob-logs-table\.bicep' = if \(!empty\(logAnalyticsWorkspaceId\)\)/);
    expect(alert).toMatch(/dependsOn: \[[^\]]*storageBlobLogsTable[^\]]*\]/);
    const tableSrc = readFileSync(join(__dirname, '..', '..', 'infra', 'storage-blob-logs-table.bicep'), 'utf8');
    expect(tableSrc).toMatch(/'Microsoft\.OperationalInsights\/workspaces\/tables@[^']+'/);
    expect(tableSrc).toMatch(/name: 'StorageBlobLogs'/);
    // A log alert cannot query a Basic-plan table.
    expect(tableSrc).toMatch(/plan: 'Analytics'/);
    // Deployment validation runs the query, so it proves the table resolves on
    // a workspace that has no StorageBlobLogs rows yet.
    expect(alert).not.toMatch(/skipQueryValidation/);
  });

  it('fires on zero snapshots in the window', () => {
    expect(alert).toMatch(/timeAggregation: 'Count'/);
    expect(alert).toMatch(/operator: 'LessThan'/);
    expect(alert).toMatch(/threshold: 1\b/);
    expect(alert).toMatch(/windowSize: 'PT\$\{staleSnapshotHours\}H'/);
    expect(src).toMatch(/^param staleSnapshotHours int = 3$/m);
  });

  it('clears on its own and notifies the same action group', () => {
    expect(alert).toMatch(/autoMitigate: true/);
    expect(alert).toMatch(/alertActionGroupId/);
    expect(resourceBlock('noSnapshotAlert')).toMatch(/alertActionGroupId/);
  });
});
