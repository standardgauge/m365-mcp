// storage-blob-logs-table.bicep — declares StorageBlobLogs in a workspace.
//
// Deployed by settings-backup.bicep into the workspace's own resource group,
// which need not be the snapshot account's. StorageBlobLogs is an Azure table:
// its schema is Azure's, so this sets only the plan. Declaring it means the
// table is there before the first row is logged, so the stale-snapshot alert,
// whose query starts with this table, can be created and evaluated on an
// install that has never written a snapshot.

@description('Name of the Log Analytics workspace, in this resource group.')
param workspaceName string

resource workspace 'Microsoft.OperationalInsights/workspaces@2022-10-01' existing = {
  name: workspaceName
}

// Analytics, because a log alert cannot query a table on the Basic plan.
resource storageBlobLogs 'Microsoft.OperationalInsights/workspaces/tables@2022-10-01' = {
  parent: workspace
  name: 'StorageBlobLogs'
  properties: {
    plan: 'Analytics'
  }
}
