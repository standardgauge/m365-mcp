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
  const start = src.search(new RegExp(`^resource ${name} `, 'm'));
  expect(start).toBeGreaterThanOrEqual(0);
  const next = src.slice(start + 1).search(/^(resource|output) /m);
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
    expect(query).toMatch(/\(StorageBlobLogs\)/);
    expect(query).toMatch(/OperationName == "PutBlob"/);
    expect(query).not.toMatch(/M365McpAudit_CL/);
  });

  it('still counts 0 before StorageBlobLogs exists, instead of failing', () => {
    // A query naming a missing table fails to evaluate and never fires. The
    // fuzzy union with an empty datatable keeps it valid on an install that
    // has never written a snapshot.
    expect(query).toMatch(/^union isfuzzy=true \(datatable\(/);
    for (const col of ['TimeGenerated: datetime', 'AccountName: string', 'OperationName: string', 'StatusCode: string', 'ObjectKey: string']) {
      expect(query).toContain(col);
    }
    expect(query).toMatch(/\) \[\]\), \(StorageBlobLogs\) \| where /);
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
