// Security rules and the subnet id for a short-lived evaluation machine: a
// virtual machine that stands in for an index for the length of an evaluation
// and is deleted at the end (docs/zone-redundancy.md, A subnet for an
// evaluation machine). main.bicep and container-app.bicep deploy it only when
// companionEvaluationSubnet is on, so with the option off neither template's
// resources nor its outputs change. The subnet itself stays in the templates'
// network resource, because a re-run sends the network's whole subnet list.
//
// The machine has to sit in this server's network: the sync loop calls an
// index writer at a private address only (docs/index-sync.md, Where the index
// is), and the identity that reads chosen sites works only inside Azure. A
// virtual machine can't go on a subnet delegated to Microsoft.App/environments,
// so it gets this undelegated subnet of its own.

param location string

@description('Name of the security group placed on the evaluation subnet.')
param nsgName string

@description('The virtual network the subnet is declared in.')
param vnetName string

@description('This server\'s environment subnet, the one source let in.')
param serverSubnetPrefix string

param subnetName string
param subnetPrefix string

@description('The one port the evaluation machine is reached on from this server\'s subnet.')
@minValue(1)
@maxValue(65535)
param port int

// In: one TCP port, from this server's subnet, and nothing else. No SSH or RDP:
// the machine is reached through the Azure control plane (run command, serial
// console), which no security rule governs. Out: nothing in the network, this
// server's private address included, then HTTP and HTTPS to the internet (the
// agent's model, this server's public address, Entra, the operating system's
// package mirrors) and Azure DNS. The deny to the network comes first, so no
// later rule can open a route into it. The machine's managed identity token
// comes from the instance metadata endpoint, which no security rule governs
// either. Without the deny-all rules Azure's defaults would let anything in the
// virtual network in on any port.
resource nsg 'Microsoft.Network/networkSecurityGroups@2024-05-01' = {
  name: nsgName
  location: location
  properties: {
    securityRules: [
      {
        name: 'AllowServerSubnetInbound'
        properties: {
          priority: 100
          direction: 'Inbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: serverSubnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: subnetPrefix
          destinationPortRange: string(port)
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
        name: 'DenyVirtualNetworkOutbound'
        properties: {
          priority: 100
          direction: 'Outbound'
          access: 'Deny'
          protocol: '*'
          sourceAddressPrefix: '*'
          sourcePortRange: '*'
          destinationAddressPrefix: 'VirtualNetwork'
          destinationPortRange: '*'
        }
      }
      {
        name: 'AllowInternetOutbound'
        properties: {
          priority: 110
          direction: 'Outbound'
          access: 'Allow'
          protocol: 'Tcp'
          sourceAddressPrefix: subnetPrefix
          sourcePortRange: '*'
          destinationAddressPrefix: 'Internet'
          destinationPortRanges: [
            '80'
            '443'
          ]
        }
      }
      {
        name: 'AllowAzureDnsOutbound'
        properties: {
          priority: 120
          direction: 'Outbound'
          access: 'Allow'
          protocol: '*'
          sourceAddressPrefix: subnetPrefix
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

// The evaluation machine's template takes these as parameters and creates no
// subnet or security rule of its own (docs/zone-redundancy.md).
output subnetId string = resourceId('Microsoft.Network/virtualNetworks/subnets', vnetName, subnetName)
output networkSecurityGroupId string = nsg.id
