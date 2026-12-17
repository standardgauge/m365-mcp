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

  it('writes to the table the alert queries', () => {
    // The alert reads StorageBlobLogs, which only a Dedicated
    // (resource-specific) destination fills; the default is AzureDiagnostics.
    expect(logs).toMatch(/logAnalyticsDestinationType: 'Dedicated'/);
    expect(alert).toMatch(/query: 'StorageBlobLogs \|/);
  });

  it('reads the storage write log, not the app audit table', () => {
    expect(alert).toMatch(/query: 'StorageBlobLogs \|/);
    expect(alert).toMatch(/OperationName == "PutBlob"/);
    expect(alert).not.toMatch(/M365McpAudit_CL/);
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
