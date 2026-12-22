// evaluation-subnet.bicep on its own, with the values main.bicep and
// container-app.bicep pass it at their defaults. Its outputs are the subnet id
// and security group an evaluation machine's template takes; a template
// snapshot does not carry a module's outputs, so this one does.
using '../evaluation-subnet.bicep'

param location = 'westus3'
param nsgName = 'm365-mcp-companion-evaluation-nsg'
param vnetName = 'm365-mcp-vnet'
param serverSubnetPrefix = '10.40.0.0/23'
param subnetName = 'companion-evaluation'
param subnetPrefix = '10.40.6.32/27'
param port = 443
