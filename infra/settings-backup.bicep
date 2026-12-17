// settings-backup.bicep — where the server keeps its settings snapshots.
//
// Policy and per-person settings live in Table Storage, which has no backup and
// no point-in-time restore. The server writes a full JSON snapshot of them on
// every change, at startup and about hourly (src/services/settingsBackup.ts)
// into the container this module creates. docs/settings-backup.md has the
// design and the restore procedure.
//
// A storage account of its own, so nothing that can reach the settings tables
// can reach the snapshots, and the account's protections apply to them alone:
//
//   - Entra sign-in only. No account key, connection string or key-signed SAS
//     is accepted.
//   - Versioned, with a version-level time-based retention policy: what was
//     written cannot be changed or deleted, by anyone, until it is
//     retentionDays old. Writing over a snapshot's name is accepted, and adds
//     a version beside the original; a restore reads the original.
//     The policy is created Unlocked (Azure allows nothing else) and is locked
//     as a go-live step; once Locked it can be lengthened and never shortened
//     or removed. See docs/customer-go-live.md.
//   - A CanNotDelete lock on the account, so the account cannot be removed
//     with the snapshots in it without first removing the lock.
//   - A lifecycle rule that deletes snapshots a day after retention ends.
//
// The runtime identity gets Storage Blob Data Contributor on the snapshot
// container only. It can write new snapshots and read old ones; the retention
// policy is what stops it changing or deleting what is already there.
//
// With a Log Analytics workspace it also sends the account's write log there
// and creates two alerts: a settings change left without a snapshot, and no
// snapshot at all for staleSnapshotHours.
//
// Deployed by main.bicep and container-app.bicep, and on its own for an
// existing install (docs/operations-runbook.md, Settings backup):
//
//   az deployment group create -g <rg> --template-file infra/settings-backup.bicep \
//     --parameters accountName=<name> runtimePrincipalId=<principal id>

@description('Azure region.')
param location string = resourceGroup().location

@description('Storage account name for snapshots, globally unique, 3-24 lowercase letters and digits.')
@minLength(3)
@maxLength(24)
param accountName string

@description('Principal id of the identity the app reaches storage with (the runtime identity).')
param runtimePrincipalId string

@description('Days each snapshot is kept, and cannot be changed or deleted. Default 90.')
@minValue(1)
@maxValue(3650)
param retentionDays int = 90

@description('State of the retention policy. Created Unlocked; set Locked once the install is verified (go-live checklist). A Locked policy cannot be unlocked, so a deployment that passes Unlocked against a locked account fails rather than weakens it.')
@allowed([
  'Unlocked'
  'Locked'
])
param retentionPolicyState string = 'Unlocked'

@description('Container the snapshots go in.')
param containerName string = 'settings-snapshots'

@description('Log Analytics workspace the audit trail goes to. When set, the snapshot account logs its writes there, and alerts fire on a settings change left without a snapshot and on a newest snapshot older than staleSnapshotHours.')
param logAnalyticsWorkspaceId string = ''

@description('Action group the alerts notify. Optional: without one they still show under Alerts in the portal.')
param alertActionGroupId string = ''

@description('Hours without a new snapshot before the stale-snapshot alert fires. Snapshots are written about hourly, so the default of 3 allows two missed ones.')
@minValue(2)
@maxValue(48)
param staleSnapshotHours int = 3

// Storage Blob Data Contributor
var blobDataContributorRoleId = 'ba92f5b4-2d11-453d-a403-e96b0029c9fe'

resource account 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  // checkov:skip=CKV_AZURE_43: the name is a parameter; Checkov cannot evaluate it statically
  // checkov:skip=CKV_AZURE_35: the Container App on the Consumption profile reaches storage over its public endpoint and is not a trusted service, so defaultAction Deny would stop every snapshot. Every request needs an Entra token with a data role on the container (shared-key access is off).
  // checkov:skip=CKV_AZURE_206: zone-redundant within the region. The snapshots are a second copy of settings that are themselves in another account; cross-region replication is an upgrade for deployments that want it.
  // checkov:skip=CKV_AZURE_33: queue logging does not apply; this account holds one blob container and no queues
  name: accountName
  location: location
  sku: {
    name: 'Standard_ZRS'
  }
  kind: 'StorageV2'
  properties: {
    supportsHttpsTrafficOnly: true
    minimumTlsVersion: 'TLS1_2'
    allowBlobPublicAccess: false
    allowSharedKeyAccess: false
    defaultToOAuthAuthentication: true
    allowCrossTenantReplication: false
    immutableStorageWithVersioning: {
      enabled: true
      immutabilityPolicy: {
        immutabilityPeriodSinceCreationInDays: retentionDays
        state: retentionPolicyState
        allowProtectedAppendWrites: false
      }
    }
  }
}

resource blobService 'Microsoft.Storage/storageAccounts/blobServices@2023-05-01' = {
  parent: account
  name: 'default'
  properties: {
    isVersioningEnabled: true
    deleteRetentionPolicy: {
      enabled: true
      days: 7
    }
    containerDeleteRetentionPolicy: {
      enabled: true
      days: 7
    }
  }
}

resource container 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = {
  parent: blobService
  name: containerName
  properties: {
    publicAccess: 'None'
  }
}

// Snapshots past retention are deleted, so the account does not grow forever.
// The retention policy makes any earlier delete fail, this rule included.
resource lifecycle 'Microsoft.Storage/storageAccounts/managementPolicies@2023-05-01' = {
  parent: account
  name: 'default'
  properties: {
    policy: {
      rules: [
        {
          name: 'expire-snapshots'
          enabled: true
          type: 'Lifecycle'
          definition: {
            filters: {
              blobTypes: [
                'blockBlob'
              ]
              prefixMatch: [
                '${containerName}/snapshots/'
              ]
            }
            actions: {
              baseBlob: {
                delete: {
                  daysAfterCreationGreaterThan: retentionDays + 1
                }
              }
              version: {
                delete: {
                  daysAfterCreationGreaterThan: retentionDays + 1
                }
              }
            }
          }
        }
      ]
    }
  }
}

resource deleteLock 'Microsoft.Authorization/locks@2020-05-01' = {
  scope: account
  name: '${accountName}-no-delete'
  properties: {
    level: 'CanNotDelete'
    notes: 'Holds the server\'s settings snapshots. Remove only when decommissioning the instance (docs/settings-backup.md).'
  }
}

resource writerRole 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: container
  name: guid(container.id, runtimePrincipalId, blobDataContributorRoleId)
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', blobDataContributorRoleId)
    principalId: runtimePrincipalId
    principalType: 'ServicePrincipal'
  }
}

// The server writes an audit row with Operation 'settings.backup' and Result
// 'denied' whenever a settings change is left without a snapshot.
resource noSnapshotAlert 'Microsoft.Insights/scheduledQueryRules@2023-03-15-preview' = if (!empty(logAnalyticsWorkspaceId)) {
  name: '${accountName}-change-without-snapshot'
  location: location
  properties: {
    displayName: 'Settings change without a snapshot'
    description: 'A settings change could not be backed up. See "Settings backup" in docs/operations-runbook.md.'
    severity: 2
    enabled: true
    scopes: [
      logAnalyticsWorkspaceId
    ]
    // The window is twice the frequency because a row takes several minutes to
    // reach the workspace. Were the two equal, a row that arrived after its own
    // window had been checked would fall between two checks and never alert.
    evaluationFrequency: 'PT15M'
    windowSize: 'PT30M'
    criteria: {
      allOf: [
        {
          query: 'M365McpAudit_CL | where Operation == "settings.backup" and Result == "denied"'
          timeAggregation: 'Count'
          operator: 'GreaterThan'
          threshold: 0
          failingPeriods: {
            numberOfEvaluationPeriods: 1
            minFailingPeriodsToAlert: 1
          }
        }
      ]
    }
    actions: {
      actionGroups: empty(alertActionGroupId) ? [] : [
        alertActionGroupId
      ]
    }
  }
}

// The account logs every blob write to the workspace. This is the storage
// service's record, not the app's, so the alert below still fires when the app
// writes nothing at all: stopped, failing before it can audit, or running with
// SETTINGS_BACKUP_BLOB_ENDPOINT unset.
//
// Dedicated sends the rows to the resource-specific StorageBlobLogs table the
// alert reads. Left unset, the API's default is the AzureDiagnostics table,
// where the alert would count nothing.
resource snapshotWriteLogs 'Microsoft.Insights/diagnosticSettings@2021-05-01-preview' = if (!empty(logAnalyticsWorkspaceId)) {
  scope: blobService
  name: 'snapshot-writes'
  properties: {
    workspaceId: logAnalyticsWorkspaceId
    logAnalyticsDestinationType: 'Dedicated'
    logs: [
      {
        category: 'StorageWrite'
        enabled: true
      }
    ]
  }
}

// StorageBlobLogs does not exist in the workspace until its first row lands, and
// a log alert whose query names a missing table fails to evaluate: it neither
// fires nor resolves, and Azure disables it after a week of failures. That is
// exactly the install that never writes a snapshot. A fuzzy union with an empty
// table of the same columns skips the missing table instead of failing, so the
// query counts 0 and the rule fires.
var staleSnapshotQuery = 'union isfuzzy=true (datatable(TimeGenerated: datetime, AccountName: string, OperationName: string, StatusCode: string, ObjectKey: string) []), (StorageBlobLogs) | where AccountName == "${accountName}" and OperationName == "PutBlob" and StatusCode == "201" and ObjectKey startswith "/${accountName}/${containerName}/snapshots/"'

// Fires when no snapshot has been stored for staleSnapshotHours, whatever the
// cause, and resolves on its own once snapshots are logged again. A stateful
// log alert resolves only after more than one healthy evaluation, so at a
// 15-minute frequency that is about 30 to 45 minutes after the next snapshot.
// Count of no rows is 0, so a silent app, a missing role or logs that stop
// arriving all fire it rather than leave it quiet.
//
// Ingestion delay: StorageBlobLogs rows arrive minutes after the write (over
// six measured). The window holds about two more hourly snapshots than it needs,
// and every one but the newest is long ingested by the time it is evaluated, so
// a delay only matters once snapshots have already stopped for close to the
// whole window.
resource staleSnapshotAlert 'Microsoft.Insights/scheduledQueryRules@2023-03-15-preview' = if (!empty(logAnalyticsWorkspaceId)) {
  name: '${accountName}-snapshot-stale'
  location: location
  dependsOn: [
    snapshotWriteLogs
  ]
  properties: {
    displayName: 'Settings snapshots stopped'
    description: 'No settings snapshot has been stored for ${staleSnapshotHours} hours. See "Settings backup" in docs/operations-runbook.md.'
    severity: 2
    enabled: true
    autoMitigate: true
    scopes: [
      logAnalyticsWorkspaceId
    ]
    evaluationFrequency: 'PT15M'
    windowSize: 'PT${staleSnapshotHours}H'
    // StorageBlobLogs exists in the workspace only once the first row lands,
    // so validating the query at deployment could fail on a new install. The
    // query itself runs either way: see staleSnapshotQuery.
    skipQueryValidation: true
    criteria: {
      allOf: [
        {
          query: staleSnapshotQuery
          timeAggregation: 'Count'
          operator: 'LessThan'
          threshold: 1
          failingPeriods: {
            numberOfEvaluationPeriods: 1
            minFailingPeriodsToAlert: 1
          }
        }
      ]
    }
    actions: {
      actionGroups: empty(alertActionGroupId) ? [] : [
        alertActionGroupId
      ]
    }
  }
}

output accountName string = account.name
output blobEndpoint string = account.properties.primaryEndpoints.blob
output containerName string = container.name
output retentionDays int = retentionDays
