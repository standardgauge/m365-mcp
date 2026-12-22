// companion-subnets.bicep on its own, with the values main.bicep and
// container-app.bicep pass it at their defaults. Its outputs are the subnet ids
// a companion service's templates take; a template snapshot does not carry a
// module's outputs, so this one does.
using '../companion-subnets.bicep'

param location = 'westus3'
param nsgName = 'm365-mcp-companion-nsg'
param vnetName = 'm365-mcp-vnet'
param serverSubnetPrefix = '10.40.0.0/23'
param environmentSubnetName = 'companion-apps'
param environmentSubnetPrefix = '10.40.4.0/23'
param databaseSubnetName = 'companion-database'
param databaseSubnetPrefix = '10.40.2.0/24'
param privateEndpointSubnetName = 'companion-private-endpoints'
param privateEndpointSubnetPrefix = '10.40.3.0/24'
param backupCheckNsgName = 'm365-mcp-companion-backup-check-nsg'
param registryEndpointGroupName = 'm365-mcp-companion-registry-endpoint'
param backupCheckSubnetName = 'companion-backup-check'
param backupCheckSubnetPrefix = '10.40.6.0/27'
