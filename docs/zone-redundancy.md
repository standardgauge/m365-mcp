# Zone redundancy

By default an instance's Container Apps environment is not zone-redundant, so
every replica can sit in the same data center. A deployment can choose to
spread replicas across the region's availability zones. This page covers the
option, what it builds, and how an existing install moves onto it.

Azure's own reference is
[Reliability in Azure Container Apps](https://learn.microsoft.com/en-us/azure/reliability/reliability-container-apps).

## What Azure requires

- **Zone redundancy is fixed when the environment is created.** It cannot be
  turned on, or off, on an existing environment. An install that wants it moves
  to a new environment ([below](#moving-an-existing-install)).
- **The environment has to be in a virtual network** with an infrastructure
  subnet. The templates build a Consumption-only environment, which needs a
  `/23` or larger, not delegated.
- **At least two replicas**, or there is nothing to spread.
- **A region with availability zones.** Deploying the option into a region
  without them fails.

Zone redundancy itself costs nothing extra. The second replica does: see
[keeping a second replica running](operations-runbook.md#keeping-a-second-replica-running)
for the figure and for what two replicas do to the per-address rate limits.

## The option

`infra/main.bicep` and `infra/container-app.bicep` take the same parameters.

| Parameter | Default | What it does |
|---|---|---|
| `zoneRedundant` | `false` | Creates the virtual network and the environment inside it with `zoneRedundant: true`, and raises the replica floor to 2. |
| `vnetAddressPrefix` | `10.40.0.0/16` | Address space of the virtual network. Used only when `zoneRedundant` is true. |
| `infrastructureSubnetPrefix` | `10.40.0.0/23` | The environment's subnet, inside `vnetAddressPrefix`. |
| `environmentName` | `<appName>-env` | Name of the environment. Changed only for the move. |
| `containerAppName` | `<appName>` | Name of the Container App, its image repository in the registry, and its container. Changed only for the move. |
| `companionSubnets` | `false` | Adds four subnets for a companion service, with security rules ([below](#subnets-for-a-companion-service)). Needs `zoneRedundant`. |
| `companionEvaluationSubnet` | `false` | Adds one subnet for a short-lived evaluation machine, with security rules ([below](#a-subnet-for-an-evaluation-machine)). Needs `zoneRedundant`. |

With `zoneRedundant` true, `minReplicas` of 1 becomes 2; 2 and 3 are kept as
given. Pass `minReplicas=3` to keep one replica per zone in a three-zone region.

With every parameter at its default, the templates deploy exactly what they did
before the option existed: no virtual network, the same environment
properties, the same names. A re-run of the template on an existing install
with the defaults changes nothing.

The option does not change ingress. The app stays publicly reachable as before
(`internal: false`); the virtual network is there because Azure requires it, not
to put the app behind a private endpoint. Storage and Key Vault are still
reached over their public endpoints with Entra tokens.

### New install

Follow the [go-live checklist](customer-go-live.md) and add the option to item
1.2:

```bash
az deployment group create --resource-group "$RG" \
  --template-file infra/main.bicep \
  --parameters ... zoneRedundant=true minReplicas=2
```

Pick `vnetAddressPrefix` so it does not overlap any network this one will ever
be peered with. The default is only a placeholder that is unlikely to collide.

Check it took:

```bash
az containerapp env show -n "$APP-env" -g "$RG" \
  --query "{zoneRedundant:properties.zoneRedundant,subnet:properties.vnetConfiguration.infrastructureSubnetId}"
az containerapp show -n "$APP" -g "$RG" --query "properties.template.scale.minReplicas"
```

Expected: `zoneRedundant` true, a subnet ID ending in
`/virtualNetworks/<appName>-vnet/subnets/container-apps`, and 2 or more.

### Network layout

| Range (defaults) | Used by |
|---|---|
| `10.40.0.0/23` | `container-apps`, the environment's infrastructure subnet |
| `10.40.2.0/24` | `companion-database`, with `companionSubnets` only; free otherwise |
| `10.40.3.0/24` | `companion-private-endpoints`, with `companionSubnets` only; free otherwise |
| `10.40.4.0/23` | `companion-apps`, with `companionSubnets` only; free otherwise |
| `10.40.6.0/27` | `companion-backup-check`, with `companionSubnets` only; free otherwise |
| `10.40.6.32/27` | `companion-evaluation`, with `companionEvaluationSubnet` only; free otherwise |
| the rest of the `/16` | Free |

Without `companionSubnets` or `companionEvaluationSubnet` the templates create the first row only. They build
no database and no private endpoint either way.

**A subnet added later belongs in the template.** A virtual network's
deployment sends its whole subnet list, so re-running these templates on a
network that has gained a subnet they do not declare tries to remove it: Azure
refuses if something uses the subnet, and deletes it if nothing does. A subnet
something else needs is added to the `vnet` resource in both templates, behind
its own parameter that defaults to off, rather than created beside them.
`companionSubnets` is the first of those, `companionEvaluationSubnet` the second.

## Subnets for a companion service

A companion service, such as a retrieval index run beside this server, can sit
in this server's virtual network in a Container Apps environment of its own,
internal only, with its own database and private connections. The network
belongs to these templates, for the reason above, so they declare the
companion's subnets and its security rules too, and the companion's own
templates take the subnet ids and create no subnet or security rule.

The fourth subnet is for one job of the companion's, a backup-age check that
lists its database server's backups through Azure Resource Manager. It runs in
an internal environment of its own, so the companion's main environment never
gets a rule to the management API, whose service tag reaches every Azure
subscription and not only yours.

It is off by default. With it off, the templates deploy and output exactly what
they did before it existed (`infra/snapshots/`, [below](#how-it-is-tested)).

The security groups and the subnet ids are in `infra/companion-subnets.bicep`, a
module both templates deploy, as the deployment `<appName>-companion-subnets`,
only with the option on. The subnets themselves stay in the templates' `vnet`
resource, for the reason above. Bicep cannot declare an output only when an
option is on, so the ids are that module deployment's outputs rather than the
template's; the template's own outputs are the same with the option on or off.

| Parameter | Default | What it does |
|---|---|---|
| `companionSubnets` | `false` | Adds the four subnets, the two security groups and the registry endpoint's application security group. Needs `zoneRedundant=true`, because the network exists only then; asking for it without fails the deployment with a message saying so. |
| `companionEnvironmentSubnetPrefix` | `10.40.4.0/23` | The companion's Container Apps environment. Delegated to `Microsoft.App/environments`: a workload profiles environment ([why](#why-a-workload-profiles-environment)). It needs a `/27` or larger; the `/23` leaves room to scale. |
| `companionDatabaseSubnetPrefix` | `10.40.2.0/24` | Delegated to `Microsoft.DBforPostgreSQL/flexibleServers`, for a PostgreSQL flexible server with private access. |
| `companionPrivateEndpointSubnetPrefix` | `10.40.3.0/24` | The companion's private endpoints: its storage, its registry, its models. |
| `companionBackupCheckSubnetPrefix` | `10.40.6.0/27` | The backup-age check's Container Apps environment. Delegated to `Microsoft.App/environments`, a workload profiles environment like the companion's; a `/27` is the smallest Azure takes and enough for one job. |

The module deployment outputs `environmentSubnetId`, `databaseSubnetId`,
`privateEndpointSubnetId`, `networkSecurityGroupId`, `backupCheckSubnetId`,
`backupCheckNetworkSecurityGroupId` and
`registryEndpointApplicationSecurityGroupId`. The companion's own deployment
reads them:

```bash
az deployment group show -g "$RG" -n m365-mcp-companion-subnets \
  --query properties.outputs
```

With the option off there is no such deployment.

### Why a workload profiles environment

Azure documents different outbound dependencies for the two environment types
([Securing a virtual network](https://learn.microsoft.com/azure/container-apps/firewall-integration#outbound)).
A workload profiles environment needs the Microsoft registry and its Front Door
dependency, Entra for managed identity, Azure Monitor for logs and Azure DNS:
the outbound allows below, and nothing more. A Consumption-only environment,
like this server's, also needs `AzureCloud` on 443, its region's `AzureCloud`
on UDP 1194 and TCP 9000, its region's Event Hubs on 5671 and 5672, and NTP on
UDP 123 to anywhere. `AzureCloud` on 443 covers most of Azure's public
endpoints, so allowing it would undo "no other internet". The companion's
subnet is therefore delegated, and its environment has to be created with
workload profiles (the Consumption profile is enough).

### The rules

One network security group, `<appName>-companion-nsg`, on the environment's
subnet. Azure applies network rules to a whole environment, not to one app,
which is why the companion has an environment of its own: this server has to
reach Microsoft Graph, and the companion must not.

| Direction | Priority | Rule |
|---|---|---|
| In | 100 | Allow TCP 443 and 31443 from this server's subnet. The one way in: HTTPS to the environment's internal ingress. 31443 is the port of the environment's edge proxy behind its internal load balancer, which is the port the packet carries when the group evaluates it. The HTTP pair, 80 and 31080, stays closed. |
| In | 110 | Allow anything from the environment's own subnet. The platform's traffic between its own nodes. |
| In | 120 | Allow TCP 30000-32767 from `AzureLoadBalancer`. The platform's health probes. |
| In | 4096 | Deny everything else. Without it Azure's default lets the whole network in on any port. |
| Out | 100 | Deny anything to this server's subnet. First, so no later rule can open a route back. |
| Out | 110 | Allow anything within the environment's own subnet. |
| Out | 120 | Allow TCP 5432 to the database subnet. |
| Out | 130 | Allow TCP 443 to the private endpoint subnet. |
| Out | 140 | Allow TCP 443 to `AzureActiveDirectory`: managed identity tokens, and Entra's public signing keys, which the companion needs to check a token. |
| Out | 150 | Allow TCP 443 to `MicrosoftContainerRegistry`, where the platform's own images come from. |
| Out | 160 | Allow TCP 443 to `AzureFrontDoor.FirstParty`, which that registry depends on. |
| Out | 170 | Allow TCP 443 to `AzureMonitor`, for the environment's logs. |
| Out | 180 | Allow port 53 to `168.63.129.16`, Azure DNS. |
| Out | 4096 | Deny everything else: no other internet, no Microsoft Graph, nothing else in the network. |

### The backup-age check's rules

A second network security group, `<appName>-companion-backup-check-nsg`, on
the `companion-backup-check` subnet. The job has no ingress, and the only place
in the network it reaches is the companion registry's private endpoint, to pull
its image.

That endpoint's addresses are allocated when the companion's template creates
it, after these templates have run, so the rule can't name them as a range.
It names an application security group instead,
`<appName>-companion-registry-endpoint`, which the module creates and outputs
as `registryEndpointApplicationSecurityGroupId`. The companion's template puts
its registry's private endpoint in that group, and the rule then matches that
endpoint's addresses and nothing else in the private endpoint subnet. Until
the endpoint joins, the check can't pull its image and never starts.

| Direction | Priority | Rule |
|---|---|---|
| In | 110 | Allow anything from the subnet itself. The platform's traffic between its own nodes. |
| In | 120 | Allow TCP 30000-32767 from `AzureLoadBalancer`. The platform's health probes. |
| In | 4096 | Deny everything else, this server and the companion's environment included. |
| Out | 100 | Deny anything to this server's subnet. |
| Out | 101 | Deny anything to the companion's environment subnet. |
| Out | 102 | Deny anything to the companion's database subnet. These three come first, so no later rule can open a route to them. |
| Out | 110 | Allow anything within the subnet itself. |
| Out | 120 | Allow TCP 443 to the registry endpoint's application security group. |
| Out | 130 | Allow TCP 443 to `AzureResourceManager`, to list the database server's backups. No other subnet gets this tag. |
| Out | 140 | Allow TCP 443 to `AzureActiveDirectory`: managed identity tokens. |
| Out | 150 | Allow TCP 443 to `MicrosoftContainerRegistry`, where the platform's own images come from. |
| Out | 160 | Allow TCP 443 to `AzureFrontDoor.FirstParty`, which that registry depends on. |
| Out | 170 | Allow TCP 443 to `AzureMonitor`, for the environment's logs. |
| Out | 180 | Allow port 53 to `168.63.129.16`, Azure DNS. |
| Out | 4096 | Deny everything else: the companion's other private endpoints, the rest of the network and the rest of the internet. |

The companion's environment can't reach this subnet either: its own group lets
in only this server's subnet and lets out nothing here.

### Elsewhere in the network

This server's own subnet gets no security group, and nothing about this
server's environment or app changes. The database and private endpoint
subnets carry no security group either: what reaches them is held by the
companion's own authentication, and the database by its delegation.

### What only a real deployment proves

The templates are checked offline; none of this has run in Azure yet.

- That the companion's environment starts and stays healthy behind these rules.
  The platform may need an exception not in the table, which is why the rules
  name every platform dependency on its own line.
- That this server's replicas reach the companion's internal ingress on 443
  from their subnet addresses, and that nothing else does. Azure documents the
  edge proxy behind the load balancer on 31443; if the group sees another port,
  rule 100 needs it.
- That the companion reaches its database, private endpoints and Entra's
  signing keys, and nothing else on the internet.
- That the deployment fails, with the message, when `companionSubnets` is set
  without `zoneRedundant`.
- That the backup-age check's environment pulls its image through the
  registry's private endpoint once that endpoint is in the application security
  group, reaches Azure Resource Manager, and reaches nothing else. A security
  rule naming an application security group whose member is a private endpoint
  is supported, but this one hasn't been watched working.
- That re-running the templates with the option on, after the companion has put
  its database and endpoints in the subnets, changes nothing.

### How it is tested

`infra/snapshots/` holds the templates evaluated offline by `bicep snapshot`,
for every option at its default, for `zoneRedundant` alone and for
`companionSubnets`. CI fails when a template no longer evaluates to its
snapshot, and `src/__tests__/companionSubnetsInvariant.test.ts` reads them:
the rules with the option on, every flow above allowed or denied as the two
tables say (`AzureCloud`, Event Hubs and NTP among the denied, and the
backup-age check's route to any private endpoint but the registry's), both
environment subnets' delegation, and, with it off, no security group, no extra subnet and
the same output keys as with every option at its default. It also checks that
taking the option's additions back out of the "on" snapshot leaves the "off"
one exactly, outputs included. `infra/snapshots/companion-subnets` evaluates the
module on its own, because a template's snapshot does not carry a module's
outputs, and the test checks its security group is the one the templates
deploy and its outputs are the subnet and group ids.

## A subnet for an evaluation machine

**For a short-lived evaluation machine only.** An outside index's evaluation
runs a throwaway copy of the index on a virtual machine in the firm's
subscription, one per participant, deleted when the evaluation ends. This
subnet is where that machine goes. A lasting index is a companion service and
goes in the [companion subnets](#subnets-for-a-companion-service), in a
Container Apps environment with its own database, not on a virtual machine
here. Turn the option off again once the evaluation's machines are deleted.

The machine has to be in this server's network. The sync loop calls an index
writer at a private address only ([index sync: where the index is](index-sync.md#where-the-index-is)),
and the managed identity that reads chosen sites works only inside Azure. A
virtual machine can't go on the companion's environment subnet, which is
delegated to `Microsoft.App/environments`, and the machine can't get a subnet
of its own beside the templates, for [the reason above](#network-layout). So
the templates declare one, undelegated, behind its own option.

It is off by default and independent of `companionSubnets`: either can be on
without the other. With it off, the templates deploy and output exactly what
they did before it existed (`infra/snapshots/`, [below](#how-the-evaluation-subnet-is-tested)).

The security group and the subnet id are in `infra/evaluation-subnet.bicep`, a
module both templates deploy, as the deployment `<appName>-evaluation-subnet`,
only with the option on. The subnet itself stays in the templates' `vnet`
resource.

| Parameter | Default | What it does |
|---|---|---|
| `companionEvaluationSubnet` | `false` | Adds the subnet and its security group. Needs `zoneRedundant=true`, because the network exists only then; asking for it without fails the deployment with a message saying so. |
| `companionEvaluationSubnetPrefix` | `10.40.6.32/27` | The machine's subnet. Not delegated. A `/27` holds a machine per participant with room to spare. |
| `companionEvaluationPort` | `443` | The one port this server reaches the machine on: the port its index writer listens on. |

The module deployment outputs `subnetId` and `networkSecurityGroupId`. The
machine's own template takes the subnet id and creates no subnet or security
rule:

```bash
az deployment group show -g "$RG" -n m365-mcp-evaluation-subnet \
  --query properties.outputs.subnetId.value -o tsv
```

### The evaluation machine's rules

A network security group, `<appName>-companion-evaluation-nsg`, on the
`companion-evaluation` subnet.

| Direction | Priority | Rule |
|---|---|---|
| In | 100 | Allow TCP `companionEvaluationPort` from this server's subnet. The sync copy runs in the same environment, so its calls come from there too. |
| In | 4096 | Deny everything else: no SSH, no RDP, nothing from the internet, the companion's subnets or another machine in this one. |
| Out | 100 | Deny anything to `VirtualNetwork`: this server's private address, the companion's subnets, the other machines. It comes first, so no later rule can open a route into the network. |
| Out | 110 | Allow TCP 80 and 443 to `Internet`: the agent's model, this server's public address, Entra, and the operating system's package mirrors, some of which serve over HTTP. |
| Out | 120 | Allow port 53 to `168.63.129.16`, Azure DNS. |
| Out | 4096 | Deny everything else. |

The machine reaches this server at its public address, through its ingress,
like any other client; the deny on the network holds it off the private one.
Replies to this server's calls go back on the same connection, which the
group allows without a rule.

There is no inbound rule for administration. Reach the machine through the
Azure control plane (`az vm run-command`, serial console), which no security
rule governs. The machine's managed identity token comes from the instance
metadata endpoint, which no security rule governs either.

The companion's environment and the backup-age check can't reach the machine
from their side either: their groups let out nothing to this subnet.

### What only a real deployment proves

The templates are checked offline; none of this has run in Azure yet.

- That the sync copy reaches the machine's writer on the port from its subnet
  addresses, and nothing else does.
- That the machine reaches its model, this server's public address and Entra
  over the rules above, and that its managed identity token arrives.
- That re-running the templates with the option on, with machines on the
  subnet, changes nothing, and that turning it off fails while a machine is
  still on it.

### How the evaluation subnet is tested

`infra/snapshots/main.evaluation-subnet` and `container-app.evaluation-subnet`
evaluate the templates with `zoneRedundant` and `companionEvaluationSubnet`,
and `infra/snapshots/evaluation-subnet` evaluates the module on its own, for
its outputs. Every other snapshot leaves the option off and did not change
when it was added. `src/__tests__/companionSubnetsInvariant.test.ts` reads
them: taking the option's security group and subnet back out of the "on"
snapshot leaves the `zone-redundant` one exactly, outputs included; the
subnet is undelegated, in a free range and clear of every companion subnet;
the rules are exactly the table above; every flow in it is allowed or denied
as the table says; and the module outputs the subnet and group ids.

## Moving an existing install

An existing install's environment cannot become zone-redundant, and a Container
App cannot change environments. So the move builds a second environment and a
second app in the same resource group, beside the running ones, and switches the
hostname over. Everything that holds state is shared and stays where it is:

- **Settings and sign-ins keep their storage account.** Sessions, the MSAL
  token cache, agent keys, deny lists, allowed sites and service settings are
  all in Table Storage. The new app is given the same account and the same
  runtime identity, so it reads the same rows.
- **The same application keys.** The new app binds the same session HMAC key
  and data encryption key from the same Key Vault, so every stored session and
  token stays readable and nobody signs in again. New keys here would be a
  rotation and would sign everyone out.
- **The same registry, Log Analytics workspace, audit rule and identities.**
  The audit trail stays in one table.

What moves is the app: the custom hostname and its certificate, the URL users'
clients point at, and the outbound IP addresses.

**Rehearse first.** Run the move against a non-production instance before a
production one. As of this page's first version the move has been checked only
by evaluating the templates offline, not run end to end on a real deployment.

The commands use:

```bash
RG=rg-m365-mcp
OLD_APP=m365-mcp;    OLD_ENV=m365-mcp-env
NEW_APP=m365-mcp-zr; NEW_ENV=m365-mcp-env-zr
HOST=your-mcp-host.example.com
```

`appName` stays what it was: it names the shared resources (registry, runtime
identity, vault, workspace), and changing it would build a second set of each.
Only `environmentName` and `containerAppName` change.

### 1. Before the window

- [ ] **Pin the instance** so nothing deploys mid-move:
      `gh variable delete AUTO_UPDATE -R <fork>`.
- [ ] **Lower the TTL** on the `$HOST` CNAME to 60 seconds, a full old-TTL
      period before the switch, so step 4 takes effect in about a minute and so
      does the way back.
- [ ] **Record the old app's configuration.** The template sets the secrets,
      the image, the probes, scale and the environment variables it knows
      about. Anything set by hand after go-live (environment variables such as
      `FUNCTIONS_REQUEST_BODY_SIZE_LIMIT` or the service switches, ingress IP
      restrictions, CORS, max replicas, CPU and memory) has to be copied across
      in step 3. Keep this file for the comparison and for the way back:

  ```bash
  az containerapp show -n "$OLD_APP" -g "$RG" -o json > old-app.json
  az containerapp env show -n "$OLD_ENV" -g "$RG" -o json > old-env.json
  jq '.properties.outboundIpAddresses' old-app.json
  ```

- [ ] **Find what lists the old outbound IPs.** The new environment has
      different ones. The incident response record lists them
      ([before you need it](incident-response.md#before-you-need-it)), and
      anything that allows this server by address (a Conditional Access named
      location, a firewall, a partner allowlist) needs the new ones once step 2
      has made them.
- [ ] **Check the region has availability zones.** The deployment in step 2
      fails if not, and nothing has changed at that point.

### 2. Build the new environment and app

The template takes the key values as parameters and writes them into the vault
as a new version. Pass the values already in the vault, never fresh ones
([application keys](operations-runbook.md#storage-key-vault-references)).
Reading them takes a data-plane role on the vault, which nobody but the runtime
identity normally holds; grant yourself **Key Vault Secrets User** for the
length of this step and remove it after. Every read is in the vault's audit log.

```bash
VAULT=$(az keyvault list -g "$RG" --query "[0].name" -o tsv)
VAULT_ID=$(az keyvault show -n "$VAULT" --query id -o tsv)
ME=$(az ad signed-in-user show --query id -o tsv)
az role assignment create --assignee-object-id "$ME" --assignee-principal-type User \
  --role "Key Vault Secrets User" --scope "$VAULT_ID"

STORAGE=$(jq -r '.properties.template.containers[0].env[] | select(.name=="AZURE_STORAGE_TABLE_ENDPOINT") | .value' old-app.json \
  | sed -E 's#https://([^.]+)\..*#\1#')
TAG=$(jq -r '.properties.template.containers[0].image' old-app.json | sed 's/.*://')
ACR=$(az acr list -g "$RG" --query "[0].name" -o tsv)

# The new app's image repository is named after it. Copy the image it should
# start on, so its first revision has something to pull.
az acr import --name "$ACR" \
  --source "$ACR.azurecr.io/$OLD_APP:$TAG" --image "$NEW_APP:$TAG"

az deployment group create --resource-group "$RG" \
  --template-file infra/container-app.bicep \
  --parameters appName=m365-mcp imageTag="$TAG" storageAccountName="$STORAGE" \
    zoneRedundant=true minReplicas=2 \
    environmentName="$NEW_ENV" containerAppName="$NEW_APP" \
    oauthRedirectUri="https://$HOST/api/auth/callback" frontendUrl="https://$HOST/" \
    azureClientId="<client-id>" azureTenantId="<tenant-id>" \
    azureClientSecret="$(az keyvault secret show --vault-name "$VAULT" -n azure-client-secret --query value -o tsv)" \
    mcpSessionHmacKey="$(az keyvault secret show --vault-name "$VAULT" -n mcp-session-hmac-key --query value -o tsv)" \
    mcpDataEncryptionKey="$(az keyvault secret show --vault-name "$VAULT" -n mcp-data-encryption-key --query value -o tsv)" \
  --query properties.outputs
```

Use `infra/container-app.bicep` whichever template built the install. It takes
the storage account as it is; `infra/main.bicep` would re-declare it. Pass the
`keyVaultName` the install was built with if it was not the default, and the
`appName` too.

`oauthRedirectUri` and `frontendUrl` are set to the custom host from the start,
so the new app needs no secret change at the switch. Without a custom host, see
[no custom hostname](#no-custom-hostname).

Re-running the template over the existing resources writes the same values
back: the runtime identity, the registry, the vault and the workspace are
unchanged, and the old app's versioned references still resolve to identical
keys. The old environment and app are not touched, since their names are not in
this deployment.

### 3. Check the new app before it takes traffic

- [ ] **Zone redundancy is on:**

  ```bash
  az containerapp env show -n "$NEW_ENV" -g "$RG" --query properties.zoneRedundant
  ```

- [ ] **It is healthy** on its own hostname:

  ```bash
  NEW_FQDN=$(az containerapp show -n "$NEW_APP" -g "$RG" --query properties.configuration.ingress.fqdn -o tsv)
  curl -fsS "https://$NEW_FQDN/health"
  ```

- [ ] **Its configuration matches the old app**, apart from what should
      differ. Copy across anything from step 1 that is missing, then compare
      again:

  ```bash
  az containerapp show -n "$NEW_APP" -g "$RG" -o json > new-app.json
  diff <(jq -S '.properties.template.containers[0].env | map({(.name): (.value // .secretRef)}) | add' old-app.json) \
       <(jq -S '.properties.template.containers[0].env | map({(.name): (.value // .secretRef)}) | add' new-app.json)
  diff <(jq -S '.properties.configuration.ingress | del(.fqdn, .customDomains)' old-app.json) \
       <(jq -S '.properties.configuration.ingress | del(.fqdn, .customDomains)' new-app.json)
  diff <(jq -S '.properties.template.scale, .properties.template.containers[0].resources' old-app.json) \
       <(jq -S '.properties.template.scale, .properties.template.containers[0].resources' new-app.json)
  ```

  Expected differences: `minReplicas` (2 or more on the new app), and none
  else. Settings changed with `az containerapp update` on the new app create a
  new revision; that is fine before the switch.

- [ ] **The three key references resolve to the same keys.** The URLs differ in
      version, the values must not:

  ```bash
  az containerapp secret list -n "$NEW_APP" -g "$RG" \
    --query "[?keyVaultUrl!=null].{name:name,keyVaultUrl:keyVaultUrl}" -o table
  ```

  Compare the values behind the two apps' references, by hash so nothing is
  printed:

  ```bash
  for s in azure-client-secret mcp-session-hmac-key mcp-data-encryption-key; do
    for f in old-app.json new-app.json; do
      url=$(jq -r --arg s "$s" '.properties.configuration.secrets[] | select(.name==$s) | .keyVaultUrl' "$f")
      printf '%s %s ' "$s" "$f"; az keyvault secret show --id "$url" --query value -o tsv | sha256sum
    done
  done
  ```

  Each pair must match. A mismatch means a fresh value was passed in step 2:
  stop, and redeploy with the vault's values before going further.

- [ ] **The audit publisher role** is on the new app's system identity (the
      template grants it; go-live item 7.2 has the check).
- [ ] **Remove your own role on the vault** from step 2:
      `az role assignment delete --assignee "$ME" --role "Key Vault Secrets User" --scope "$VAULT_ID"`.
- [ ] **Update the outbound IP allowlists** found in step 1 with the new app's
      `properties.outboundIpAddresses`. Keep the old ones listed until step 6.

### 4. Switch the hostname

A custom domain is bound to one app at a time
([Microsoft's domain binding rules](https://learn.microsoft.com/en-us/azure/container-apps/rule-based-routing-custom-domain)),
so the hostname cannot sit on both apps at once. It comes off the old app
first, then goes on the new one. The certificate for `$HOST` is a managed
certificate, which Azure issues only once the hostname's CNAME points at the
app it is bound to. Between taking the hostname off the old app and the new
app's certificate being issued, requests to `$HOST` fail: expect a few minutes
of outage. Pick a quiet hour and tell users.

A deployment that runs an edge (Front Door, Application Gateway) in front of
the app has no outage: the hostname and its certificate live on the edge, so it
changes the edge's origin to `$NEW_FQDN` and skips steps 1 to 4 below.

1. **Add the domain verification record** for the new app, before the window.
   Its value may differ from the old app's; if it does, add it as a second
   value on `asuid.$HOST` rather than replacing the first, so the old app can
   bind the hostname again on the way back.

   ```bash
   az containerapp show -n "$NEW_APP" -g "$RG" --query properties.customDomainVerificationId -o tsv
   ```

2. **Take the hostname off the old app**, and delete the old environment's
   managed certificate for it. The outage starts here. The certificate would
   stop renewing once the CNAME moves anyway, and the way back issues a fresh
   one.

   ```bash
   az containerapp hostname delete -n "$OLD_APP" -g "$RG" --hostname "$HOST" --yes
   OLD_CERT=$(az containerapp env certificate list -n "$OLD_ENV" -g "$RG" \
     --managed-certificates-only --query "[?properties.subjectName=='$HOST'].name" -o tsv)
   az containerapp env certificate delete -n "$OLD_ENV" -g "$RG" --certificate "$OLD_CERT" --yes
   ```

3. **Point the CNAME** for `$HOST` at `$NEW_FQDN`.
4. **Bind the hostname** on the new app. The bind issues the managed
   certificate, which needs the CNAME from 3 to be visible:

   ```bash
   az containerapp hostname add  -n "$NEW_APP" -g "$RG" --hostname "$HOST"
   az containerapp hostname bind -n "$NEW_APP" -g "$RG" --hostname "$HOST" \
     --environment "$NEW_ENV" --validation-method CNAME
   az containerapp hostname list -n "$NEW_APP" -g "$RG" -o table
   ```

   The outage ends when `$HOST` shows `SniEnabled`. If the add or the bind
   fails and a retry does not clear it, take [the way back](#the-way-back)
   rather than leave the hostname unbound.
5. **Point the deploy workflow at the new app**: set the fork's
   `CONTAINER_APP_NAME` repository variable to `$NEW_APP`. The image
   repository follows it.

**The Entra redirect URI does not change** when there is a custom host: it is
`https://$HOST/api/auth/callback` before and after, and the registration needs
no edit. The same holds for the logout URL.

### 5. Check after the switch

- [ ] `curl -sI "https://$HOST/"` returns HTTP/2 200 with a
      `strict-transport-security` header, and
      `az containerapp hostname list -n "$NEW_APP" -g "$RG"` shows `$HOST` as
      `SniEnabled`.
- [ ] `az containerapp exec -n "$NEW_APP" -g "$RG" --command "printenv OAUTH_REDIRECT_URI FRONTEND_URL"`
      prints the custom host values.
- [ ] **A user who was signed in before the move** makes a tool call without
      signing in again. This is the check that the storage and keys came
      across; a fresh sign-in proves less.
- [ ] A browser sign-in completes and the admin console opens.
- [ ] Requests show in the new app's logs and the audit table:
      [functional smoke](operations-runbook.md#functional-smoke).
- [ ] Run one deploy through the workflow to the new app (or wait for the next
      canonical release), then re-enable `AUTO_UPDATE` if the instance tracks
      upstream.
- [ ] Update the instance record: app and environment names, outbound IPs, and
      that the environment is zone-redundant.

### 6. Retire the old app

Keep the old app and environment running for a soak period, a week is
reasonable, so the way back stays a rebind rather than a rebuild. Both apps
share storage and keys, so a user who lands on either one does not notice.
The old app no longer holds the hostname, so it serves nothing on `$HOST`
during the soak; it is reachable only on its own generated FQDN. Then:

```bash
az containerapp delete -n "$OLD_APP" -g "$RG" --yes
az containerapp env delete -n "$OLD_ENV" -g "$RG" --yes
```

Remove the old outbound IPs from the allowlists, and the old `asuid` value from
DNS. Do **not** delete the storage account, the vault, the identities, the
registry or the workspace: the new app uses all of them. Old image tags under
`$OLD_APP` in the registry can be deleted once nothing needs to roll back to
them.

### The way back

Before step 4 there is nothing to undo on the old app. Delete what step 2
built:

```bash
az containerapp delete -n "$NEW_APP" -g "$RG" --yes
az containerapp env delete -n "$NEW_ENV" -g "$RG" --yes
az network vnet delete -n m365-mcp-vnet -g "$RG"
# Only if step 2 also passed companionSubnets=true:
az network nsg delete -n m365-mcp-companion-nsg -g "$RG"
```

After step 4, until step 6, the hostname moves back the same way it came, with
the same few minutes of outage. A deployment with an edge points the edge's
origin back at the old app's FQDN instead and skips 1 to 3.

1. **Take the hostname off the new app** and delete the new environment's
   managed certificate for it:

   ```bash
   az containerapp hostname delete -n "$NEW_APP" -g "$RG" --hostname "$HOST" --yes
   NEW_CERT=$(az containerapp env certificate list -n "$NEW_ENV" -g "$RG" \
     --managed-certificates-only --query "[?properties.subjectName=='$HOST'].name" -o tsv)
   az containerapp env certificate delete -n "$NEW_ENV" -g "$RG" --certificate "$NEW_CERT" --yes
   ```

2. **Point the CNAME** for `$HOST` back at the old app's FQDN
   (`jq -r .properties.configuration.ingress.fqdn old-app.json`).
3. **Bind the hostname on the old app** again. This issues a new managed
   certificate in the old environment; the outage ends when it shows
   `SniEnabled`:

   ```bash
   az containerapp hostname add  -n "$OLD_APP" -g "$RG" --hostname "$HOST"
   az containerapp hostname bind -n "$OLD_APP" -g "$RG" --hostname "$HOST" \
     --environment "$OLD_ENV" --validation-method CNAME
   az containerapp hostname list -n "$OLD_APP" -g "$RG" -o table
   ```

4. Set `CONTAINER_APP_NAME` back to `$OLD_APP`.
5. The old app is on the image it had at step 1. If a deploy reached the new
   app since, deploy the same tag to the old one.

Nobody signs in again either way: sessions created on the new app are rows in
the same tables, under the same keys, and the old app reads them.

After step 6 the way back is the same move in the other direction, with
`zoneRedundant=false` and new names.

### No custom hostname

An install that serves on the app's generated hostname
(`<app>.<environment default domain>`) cannot keep its URL: the new
environment has a different default domain. The redirect URI and every
client's configured URL change. Two ways through:

- **Add a custom hostname first**, on the old app, as in go-live item 3, and
  move clients onto it. Then do the move above. This is the better path.
- **Move with the URL change.** In step 2 pass `oauthRedirectUri` and
  `frontendUrl` for `$NEW_FQDN`, which is only known after the deployment, so
  set them afterwards with `az containerapp secret set` and a new revision
  ([redirect URI mismatch](operations-runbook.md#issue-oauth-redirect-uri-mismatch-after-domain-change)).
  Add `https://$NEW_FQDN/api/auth/callback` and the matching logout URL to the
  Entra registration beside the old ones. Keep the old ones until step 6, so
  the way back still signs in. Each user changes the URL their client uses.
