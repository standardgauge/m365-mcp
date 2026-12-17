// Security rules and subnet ids for a companion service run beside this server
// in its virtual network (docs/zone-redundancy.md, Subnets for a companion
// service). main.bicep and container-app.bicep deploy it only when
// companionSubnets is on, so with the option off neither template's resources
// nor its outputs change. The three subnets themselves stay in the templates'
// network resource, because a re-run sends the network's whole subnet list.
//
// The companion's environment is a workload profiles environment (its subnet
// is delegated to Microsoft.App/environments). That type's documented outbound
// dependencies are the Microsoft registry and its Front Door dependency,
// Entra, Azure Monitor and Azure DNS, which is what the rules below allow. A
// Consumption-only environment would also need AzureCloud on 443, the regional
// control plane on 1194 and 9000, Event Hubs and NTP to anywhere, which this
// boundary does not allow.
// https://learn.microsoft.com/azure/container-apps/firewall-integration

param location string

@description('Name of the security group placed on the companion environment subnet.')
param nsgName string

@description('The virtual network the subnets are declared in.')
param vnetName string

@description('This server\'s environment subnet.')
param serverSubnetPrefix string

param environmentSubnetName string
param environmentSubnetPrefix string
param databaseSubnetName string
param databaseSubnetPrefix string
param privateEndpointSubnetName string
param privateEndpointSubnetPrefix string

// Rules for the companion service's environment subnet. In: one port, 443 on
// the environment's internal ingress, from this server's subnet. Out: its
// database on 5432 and its private endpoints on 443, plus the Azure platform
// services a Container Apps environment needs to run: Entra (managed identity
// tokens, and the public signing keys a token is checked against), the
// Microsoft registry the platform's own images come from and its Front Door
// dependency, Azure Monitor for logs, and Azure DNS. Nothing else on the
// internet, and nothing to this server's subnet: that deny comes first, so no
// later rule can open it. The allows inside the subnet and from Azure Load
// Balancer are the platform's own traffic. Without the deny-all rules Azure's
// defaults would let anything in the virtual network in on any port and
// anything out to the internet.
resource nsg 'Microsoft.Network/networkSecurityGroups@2024-05-01' = {
  name: nsgName
  location: location
  properties: {
    securityRules: [
      {
        name: 'AllowServerSubnetHttpsInbound'
        properties: {
          priority: 100
          direction: 'Inbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: serverSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: environmentSubnetPrefix
          // 443 is the internal ingress; 31443 is the environment's edge proxy
          // behind the internal load balancer, the port the packet carries
          // when this group sees it.
          destinationPortRanges: [
            '443'
            '31443'
          ]
        }
      }
      {
        name: 'AllowEnvironmentInternalInbound'
        properties: {
          priority: 110
          direction: 'Inbound'
          access: 'Allow'
          protocol: '*'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: environmentSubnetPrefix
          destinationPortRange: '*'
        }
      }
      {
        name: 'AllowLoadBalancerProbesInbound'
        properties: {
          priority: 120
          direction: 'Inbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: 'AzureLoadBalancer'
          sourcePortRange: '*'
          destinationAddressPrefix: environmentSubnetPrefix
          destinationPortRange: '30000-32767'
        }
      }
      {
        name: 'DenyAllInbound'
        properties: {
          priority: 4096
          direction: 'Inbound'
          access: 'Deny'
          protocol: '*'
          sourceAddressPrefix: '*'
          sourcePortRange: '*'
          destinationAddressPrefix: '*'
          destinationPortRange: '*'
        }
      }
      {
        name: 'DenyServerSubnetOutbound'
        properties: {
          priority: 100
          direction: 'Outbound'
          access: 'Deny'
          protocol: '*'
          sourceAddressPrefix: '*'
          sourcePortRange: '*'
          destinationAddressPrefix: serverSubnetPrefix
          destinationPortRange: '*'
        }
      }
      {
        name: 'AllowEnvironmentInternalOutbound'
        properties: {
          priority: 110
          direction: 'Outbound'
          access: 'Allow'
          protocol: '*'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: environmentSubnetPrefix
          destinationPortRange: '*'
        }
      }
      {
        name: 'AllowDatabaseOutbound'
        properties: {
          priority: 120
          direction: 'Outbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: databaseSubnetPrefix
          destinationPortRange: '5432'
        }
      }
      {
        name: 'AllowPrivateEndpointsOutbound'
        properties: {
          priority: 130
          direction: 'Outbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: privateEndpointSubnetPrefix
          destinationPortRange: '443'
        }
      }
      {
        name: 'AllowEntraOutbound'
        properties: {
          priority: 140
          direction: 'Outbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: 'AzureActiveDirectory'
          destinationPortRange: '443'
        }
      }
      {
        name: 'AllowMicrosoftContainerRegistryOutbound'
        properties: {
          priority: 150
          direction: 'Outbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: 'MicrosoftContainerRegistry'
          destinationPortRange: '443'
        }
      }
      {
        name: 'AllowFrontDoorFirstPartyOutbound'
        properties: {
          priority: 160
          direction: 'Outbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: 'AzureFrontDoor.FirstParty'
          destinationPortRange: '443'
        }
      }
      {
        name: 'AllowAzureMonitorOutbound'
        properties: {
          priority: 170
          direction: 'Outbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: 'AzureMonitor'
          destinationPortRange: '443'
        }
      }
      {
        name: 'AllowAzureDnsOutbound'
        properties: {
          priority: 180
          direction: 'Outbound'
          access: 'Allow'
          protocol: '*'
          sourceAddressPrefix: environmentSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: '168.63.129.16'
          destinationPortRange: '53'
        }
      }
      {
        name: 'DenyAllOutbound'
        properties: {
          priority: 4096
          direction: 'Outbound'
          access: 'Deny'
          protocol: '*'
          sourceAddressPrefix: '*'
          sourcePortRange: '*'
          destinationAddressPrefix: '*'
          destinationPortRange: '*'
        }
      }
    ]
  }
}

// The companion service's templates take these as parameters and create no
// subnet or security rule of their own. Read them from this module's
// deployment (docs/zone-redundancy.md).
output environmentSubnetId string = resourceId('Microsoft.Network/virtualNetworks/subnets', vnetName, environmentSubnetName)
output databaseSubnetId string = resourceId('Microsoft.Network/virtualNetworks/subnets', vnetName, databaseSubnetName)
output privateEndpointSubnetId string = resourceId('Microsoft.Network/virtualNetworks/subnets', vnetName, privateEndpointSubnetName)
output networkSecurityGroupId string = nsg.id
