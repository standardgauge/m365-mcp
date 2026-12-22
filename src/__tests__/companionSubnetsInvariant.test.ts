/**
 * Companion subnets invariant.
 *
 * With `companionSubnets=true` (and `zoneRedundant=true`, which creates the
 * virtual network) both templates add four subnets for a companion service
 * run beside this server, and security rules on the first and the fourth
 * (docs/zone-redundancy.md, Subnets for a companion service). The fourth is
 * for the companion's backup-age check, the one job that reaches Azure
 * Resource Manager. The security groups, the application security group the
 * companion's registry endpoint joins, and the subnet ids come from
 * companion-subnets.bicep, a module the
 * templates deploy only with the option on. Off by default, and off must deploy
 * and output exactly what the templates did before the option existed.
 *
 * A second option, `companionEvaluationSubnet`, adds one undelegated subnet
 * for a short-lived evaluation machine, from its own module,
 * evaluation-subnet.bicep. It is held to the same rule.
 *
 * The test reads what the templates would deploy, not their source: the
 * snapshots under infra/snapshots/ are the templates evaluated offline by
 * `bicep snapshot`, and CI's Template Snapshots job fails when a template no
 * longer evaluates to its snapshot (scripts/bicep-snapshots.sh).
 */
import { readFileSync } from 'fs';
import { join } from 'path';

const root = join(__dirname, '..', '..');
const read = (p: string): string => readFileSync(join(root, p), 'utf8');

interface Resource {
  type: string;
  name: string;
  properties?: Record<string, unknown>;
  [key: string]: unknown;
}
interface Snapshot {
  predictedResources: Resource[];
  outputs: Record<string, unknown>;
}
interface Subnet {
  name: string;
  properties: {
    addressPrefix: string;
    networkSecurityGroup?: { id: string };
    delegations?: { name: string; properties: { serviceName: string } }[];
  };
}
interface Rule {
  name: string;
  properties: {
    priority: number;
    direction: 'Inbound' | 'Outbound';
    access: 'Allow' | 'Deny';
    protocol: string;
    sourceAddressPrefix: string;
    sourcePortRange: string;
    destinationAddressPrefix?: string;
    destinationApplicationSecurityGroups?: { id: string }[];
    destinationPortRange?: string;
    destinationPortRanges?: string[];
  };
}

const snapshot = (name: string): Snapshot =>
  JSON.parse(read(`infra/snapshots/${name}.snapshot.json`)) as Snapshot;

const VNET = 'Microsoft.Network/virtualNetworks';
const NSG = 'Microsoft.Network/networkSecurityGroups';
const ASG = 'Microsoft.Network/applicationSecurityGroups';
const MODULE = 'companion-subnets';

const byType = (s: Snapshot, type: string): Resource[] =>
  s.predictedResources.filter((r) => r.type === type);
const subnetsOf = (s: Snapshot): Subnet[] => {
  const [vnet] = byType(s, VNET);
  return (vnet.properties as { subnets: Subnet[] }).subnets;
};
const named = (s: Snapshot, type: string, name: string): Resource => {
  const found = byType(s, type).find((r) => r.name === name);
  if (!found) throw new Error(`no ${type} ${name}`);
  return found;
};
const subnet = (s: Snapshot, name: string): Subnet => {
  const found = subnetsOf(s).find((x) => x.name === name);
  if (!found) throw new Error(`no subnet ${name}`);
  return found;
};

// ── IPv4 prefixes ────────────────────────────────────────────────────────────
const toInt = (ip: string): number =>
  ip.split('.').reduce((n, octet) => n * 256 + Number(octet), 0);
const range = (cidr: string): [number, number] => {
  const [ip, bits] = cidr.split('/');
  const size = 2 ** (32 - Number(bits ?? 32));
  const start = toInt(ip);
  return [start, start + size - 1];
};
const inside = (inner: string, outer: string): boolean => {
  const [a, b] = range(inner);
  const [c, d] = range(outer);
  return a >= c && b <= d;
};
const overlaps = (x: string, y: string): boolean => {
  const [a, b] = range(x);
  const [c, d] = range(y);
  return a <= d && c <= b;
};
const isCidr = (s: string): boolean => /^\d+\.\d+\.\d+\.\d+(\/\d+)?$/.test(s);

// ── Network security group evaluation ───────────────────────────────────────
// Azure applies the matching rule with the lowest priority number, custom
// rules first and then its defaults. An address is either an IP in the
// network or a service tag; VirtualNetwork matches any address in the
// network's space, Internet any address outside it. A rule naming application
// security groups matches the addresses of their members, given as groups.
const AZURE_DEFAULTS: Rule[] = [
  ['AllowVnetInBound', 65000, 'Inbound', 'Allow', 'VirtualNetwork', 'VirtualNetwork'],
  ['AllowAzureLoadBalancerInBound', 65001, 'Inbound', 'Allow', 'AzureLoadBalancer', '*'],
  ['DenyAllInBound', 65500, 'Inbound', 'Deny', '*', '*'],
  ['AllowVnetOutBound', 65000, 'Outbound', 'Allow', 'VirtualNetwork', 'VirtualNetwork'],
  ['AllowInternetOutBound', 65001, 'Outbound', 'Allow', '*', 'Internet'],
  ['DenyAllOutBound', 65500, 'Outbound', 'Deny', '*', '*'],
].map(([name, priority, direction, access, src, dst]) => ({
  name: name as string,
  properties: {
    priority: priority as number,
    direction: direction as 'Inbound' | 'Outbound',
    access: access as 'Allow' | 'Deny',
    protocol: '*',
    sourceAddressPrefix: src as string,
    sourcePortRange: '*',
    destinationAddressPrefix: dst as string,
    destinationPortRange: '*',
  },
}));

interface Flow {
  direction: 'Inbound' | 'Outbound';
  protocol: 'Tcp' | 'Udp';
  from: string;
  to: string;
  port: number;
}

function decide(
  rules: Rule[],
  vnetSpace: string,
  flow: Flow,
  groups: Record<string, string[]> = {},
): string {
  const addressMatches = (rulePrefix: string, address: string): boolean => {
    if (rulePrefix === '*') return true;
    if (isCidr(rulePrefix)) return isCidr(address) && inside(address, rulePrefix);
    if (rulePrefix === 'VirtualNetwork') return isCidr(address) && inside(address, vnetSpace);
    if (rulePrefix === 'Internet') return address === 'Internet';
    return rulePrefix === address;
  };
  const portMatches = (r: Rule): boolean =>
    (r.properties.destinationPortRanges ?? [r.properties.destinationPortRange ?? '']).some((spec) => {
      if (spec === '*') return true;
      const [lo, hi] = spec.split('-').map(Number);
      return flow.port >= lo && flow.port <= (hi ?? lo);
    });
  const match = [...rules, ...AZURE_DEFAULTS]
    .filter((r) => r.properties.direction === flow.direction)
    .filter((r) => r.properties.protocol === '*' || r.properties.protocol === flow.protocol)
    .filter((r) => addressMatches(r.properties.sourceAddressPrefix, flow.from))
    .filter((r) =>
      r.properties.destinationApplicationSecurityGroups
        ? r.properties.destinationApplicationSecurityGroups.some((g) => (groups[g.id] ?? []).includes(flow.to))
        : addressMatches(r.properties.destinationAddressPrefix ?? '', flow.to),
    )
    .filter(portMatches)
    .sort((a, b) => a.properties.priority - b.properties.priority)[0];
  return `${match.properties.access} (${match.name})`;
}

const templates = ['main', 'container-app'];

describe('companion subnets invariant', () => {
  it.each(templates)('%s.bicep takes companionSubnets as a parameter defaulting to false', (t) => {
    expect(read(`infra/${t}.bicep`)).toMatch(/^param companionSubnets bool = false$/m);
  });

  it.each(templates)('the %s snapshots for the off cases leave companionSubnets at its default', (t) => {
    for (const off of ['default', 'zone-redundant']) {
      expect(read(`infra/snapshots/${t}.${off}.bicepparam`)).not.toMatch(/companionSubnets/);
    }
    expect(read(`infra/snapshots/${t}.companion-subnets.bicepparam`)).toMatch(
      /^param companionSubnets = true$/m,
    );
  });

  describe.each(templates)('%s.bicep with the option off', (t) => {
    it('deploys no network at all by default', () => {
      const s = snapshot(`${t}.default`);
      expect(s.predictedResources.filter((r) => r.type.startsWith('Microsoft.Network/'))).toEqual([]);
    });

    it('deploys the zone-redundant network with only the server subnet, and no security group', () => {
      const s = snapshot(`${t}.zone-redundant`);
      expect(byType(s, NSG)).toEqual([]);
      expect(subnetsOf(s)).toEqual([
        { name: 'container-apps', properties: { addressPrefix: '10.40.0.0/23' } },
      ]);
    });

    it('adds no outputs, and the option on adds none either', () => {
      // Bicep cannot declare an output conditionally, so the ids are the
      // module's outputs, not the template's. The template's own output keys
      // are the same in every case.
      const keys = (name: string): string[] => Object.keys(snapshot(name).outputs).sort();
      expect(keys(`${t}.zone-redundant`)).toEqual(keys(`${t}.default`));
      expect(keys(`${t}.companion-subnets`)).toEqual(keys(`${t}.default`));
      expect(keys(`${t}.default`).filter((k) => /companion/i.test(k))).toEqual([]);
    });

    it('deploys the module only with the option on', () => {
      expect(read(`infra/${t}.bicep`)).toMatch(
        /^module companionNetwork 'companion-subnets\.bicep' = if \(companionSubnetsActive\) \{$/m,
      );
    });

    it('adds nothing but the security groups, the application security group and four subnets when turned on', () => {
      // Take the option's additions back out of the "on" snapshot: what is left
      // has to be the "off" snapshot, resource for resource and output for
      // output.
      const on = snapshot(`${t}.companion-subnets`);
      const off = snapshot(`${t}.zone-redundant`);
      const stripped = on.predictedResources
        .filter((r) => r.type !== NSG && r.type !== ASG)
        .map((r) =>
          r.type === VNET
            ? {
                ...r,
                properties: {
                  ...r.properties,
                  subnets: subnetsOf(on).filter((x) => !x.name.startsWith('companion-')),
                },
              }
            : r,
        );
      expect(stripped).toEqual(off.predictedResources);
      expect(on.outputs).toEqual(off.outputs);
    });
  });

  describe.each(templates)('%s.bicep with the option on', (t) => {
    const s = snapshot(`${t}.companion-subnets`);
    const vnetSpace = (byType(s, VNET)[0].properties as { addressSpace: { addressPrefixes: string[] } })
      .addressSpace.addressPrefixes[0];
    const server = subnet(s, 'container-apps').properties.addressPrefix;
    const env = subnet(s, 'companion-apps');
    const db = subnet(s, 'companion-database');
    const pe = subnet(s, 'companion-private-endpoints');
    const nsg = named(s, NSG, 'm365-mcp-companion-nsg');
    const rules = (nsg.properties as { securityRules: Rule[] }).securityRules;

    it('places the four subnets in free ranges of the network', () => {
      const check = subnet(s, 'companion-backup-check');
      const prefixes = [server, env, db, pe, check].map((x) =>
        typeof x === 'string' ? x : x.properties.addressPrefix,
      );
      expect(prefixes).toEqual(['10.40.0.0/23', '10.40.4.0/23', '10.40.2.0/24', '10.40.3.0/24', '10.40.6.0/27']);
      for (const p of prefixes) expect(inside(p, vnetSpace)).toBe(true);
      for (let i = 0; i < prefixes.length; i++) {
        for (let j = i + 1; j < prefixes.length; j++) {
          expect(overlaps(prefixes[i], prefixes[j])).toBe(false);
        }
      }
    });

    it('delegates the database subnet to PostgreSQL flexible server and nothing else', () => {
      expect(db.properties.delegations?.map((d) => d.properties.serviceName)).toEqual([
        'Microsoft.DBforPostgreSQL/flexibleServers',
      ]);
      expect(pe.properties.delegations).toBeUndefined();
    });

    it('delegates the environment subnet to a workload profiles environment', () => {
      // A Consumption-only environment takes an undelegated subnet and needs
      // AzureCloud, Event Hubs and NTP outbound, which these rules deny.
      expect(env.properties.delegations?.map((d) => d.properties.serviceName)).toEqual([
        'Microsoft.App/environments',
      ]);
    });

    it('puts the security group on the environment subnet', () => {
      expect(env.properties.networkSecurityGroup?.id).toMatch(
        /\/networkSecurityGroups\/m365-mcp-companion-nsg$/,
      );
      // This server's own subnet is not touched.
      expect(subnet(s, 'container-apps')).toEqual({
        name: 'container-apps',
        properties: { addressPrefix: '10.40.0.0/23' },
      });
    });

    it('deploys the module as its own snapshot evaluates it', () => {
      // The module snapshot carries its outputs; a template snapshot does not.
      // Same security group here means the template passes the module the
      // values the module snapshot was taken with.
      const m = snapshot(MODULE);
      expect(byType(m, NSG)).toEqual(byType(s, NSG));
      expect(byType(m, ASG)).toEqual(byType(s, ASG));
    });

    it('outputs the four subnet ids, both security groups and the registry endpoint group from the module', () => {
      const vnetId = byType(s, VNET)[0].id as string;
      expect(snapshot(MODULE).outputs).toEqual({
        environmentSubnetId: `${vnetId}/subnets/companion-apps`,
        databaseSubnetId: `${vnetId}/subnets/companion-database`,
        privateEndpointSubnetId: `${vnetId}/subnets/companion-private-endpoints`,
        networkSecurityGroupId: nsg.id,
        backupCheckSubnetId: `${vnetId}/subnets/companion-backup-check`,
        backupCheckNetworkSecurityGroupId: named(s, NSG, 'm365-mcp-companion-backup-check-nsg').id,
        registryEndpointApplicationSecurityGroupId: named(s, ASG, 'm365-mcp-companion-registry-endpoint').id,
      });
    });

    it('declares exactly these rules', () => {
      const table = rules.map((r) => {
        const p = r.properties;
        return [p.direction, p.priority, p.access, p.protocol, p.sourceAddressPrefix,
          p.destinationAddressPrefix, p.destinationPortRanges?.join(',') ?? p.destinationPortRange].join(' ');
      });
      expect(table).toEqual([
        'Inbound 100 Allow Tcp 10.40.0.0/23 10.40.4.0/23 443,31443',
        'Inbound 110 Allow * 10.40.4.0/23 10.40.4.0/23 *',
        'Inbound 120 Allow Tcp AzureLoadBalancer 10.40.4.0/23 30000-32767',
        'Inbound 4096 Deny * * * *',
        'Outbound 100 Deny * * 10.40.0.0/23 *',
        'Outbound 110 Allow * 10.40.4.0/23 10.40.4.0/23 *',
        'Outbound 120 Allow Tcp 10.40.4.0/23 10.40.2.0/24 5432',
        'Outbound 130 Allow Tcp 10.40.4.0/23 10.40.3.0/24 443',
        'Outbound 140 Allow Tcp 10.40.4.0/23 AzureActiveDirectory 443',
        'Outbound 150 Allow Tcp 10.40.4.0/23 MicrosoftContainerRegistry 443',
        'Outbound 160 Allow Tcp 10.40.4.0/23 AzureFrontDoor.FirstParty 443',
        'Outbound 170 Allow Tcp 10.40.4.0/23 AzureMonitor 443',
        'Outbound 180 Allow * 10.40.4.0/23 168.63.129.16 53',
        'Outbound 4096 Deny * * * *',
      ]);
    });

    // Addresses inside each subnet, for the flows below.
    const serverIp = '10.40.1.10';
    const envIp = '10.40.4.20';
    const envIp2 = '10.40.5.30';
    const dbIp = '10.40.2.4';
    const peIp = '10.40.3.4';
    const elsewhereInVnet = '10.40.200.1';

    const flows: [string, Flow, 'Allow' | 'Deny'][] = [
      // In: one port, from this server's subnet.
      ['this server to the environment on 443', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: envIp, port: 443 }, 'Allow'],
      ['this server to the environment\'s edge proxy on 31443', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: envIp, port: 31443 }, 'Allow'],
      ['this server to the environment on 80', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: envIp, port: 80 }, 'Deny'],
      ['this server to the environment on 5432', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: envIp, port: 5432 }, 'Deny'],
      ['this server to the environment on 31080, the edge proxy\'s HTTP port', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: envIp, port: 31080 }, 'Deny'],
      ['elsewhere in the network to the edge proxy on 31443', { direction: 'Inbound', protocol: 'Tcp', from: elsewhereInVnet, to: envIp, port: 31443 }, 'Deny'],
      ['elsewhere in the network to the environment on 443', { direction: 'Inbound', protocol: 'Tcp', from: elsewhereInVnet, to: envIp, port: 443 }, 'Deny'],
      ['the private endpoint subnet to the environment on 443', { direction: 'Inbound', protocol: 'Tcp', from: peIp, to: envIp, port: 443 }, 'Deny'],
      ['the database subnet to the environment', { direction: 'Inbound', protocol: 'Tcp', from: dbIp, to: envIp, port: 443 }, 'Deny'],
      ['the internet to the environment on 443', { direction: 'Inbound', protocol: 'Tcp', from: 'Internet', to: envIp, port: 443 }, 'Deny'],
      ['the platform load balancer probing the environment', { direction: 'Inbound', protocol: 'Tcp', from: 'AzureLoadBalancer', to: envIp, port: 30001 }, 'Allow'],
      ['the platform load balancer on any other port', { direction: 'Inbound', protocol: 'Tcp', from: 'AzureLoadBalancer', to: envIp, port: 22 }, 'Deny'],
      ['the environment to itself', { direction: 'Inbound', protocol: 'Tcp', from: envIp2, to: envIp, port: 8080 }, 'Allow'],
      // Out: the database and private endpoints.
      ['the environment to the database on 5432', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: dbIp, port: 5432 }, 'Allow'],
      ['the environment to the database on 22', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: dbIp, port: 22 }, 'Deny'],
      ['the environment to a private endpoint on 443', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: peIp, port: 443 }, 'Allow'],
      ['the environment to a private endpoint on 1433', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: peIp, port: 1433 }, 'Deny'],
      // Out: the platform services, Entra's signing keys among them.
      ['the environment to Entra on 443', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'AzureActiveDirectory', port: 443 }, 'Allow'],
      ['the environment to the Microsoft registry on 443', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'MicrosoftContainerRegistry', port: 443 }, 'Allow'],
      ['the environment to Azure Monitor on 443', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'AzureMonitor', port: 443 }, 'Allow'],
      ['the environment to Azure DNS', { direction: 'Outbound', protocol: 'Udp', from: envIp, to: '168.63.129.16', port: 53 }, 'Allow'],
      // No other internet.
      ['the environment to the internet on 443', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'Internet', port: 443 }, 'Deny'],
      ['the environment to Microsoft Graph on 443', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'MicrosoftGraph', port: 443 }, 'Deny'],
      ['the environment to AzureCloud on 443, which only a Consumption-only environment needs', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'AzureCloud', port: 443 }, 'Deny'],
      ['the environment to NTP on the internet', { direction: 'Outbound', protocol: 'Udp', from: envIp, to: 'Internet', port: 123 }, 'Deny'],
      ['the environment to Event Hubs', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'EventHub', port: 5671 }, 'Deny'],
      ['the environment to Azure Storage on 443, not through a private endpoint', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: 'Storage', port: 443 }, 'Deny'],
      ['the environment to elsewhere in the network', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: elsewhereInVnet, port: 443 }, 'Deny'],
      // No route back to this server, on any port.
      ['the environment to this server on 443', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: serverIp, port: 443 }, 'Deny'],
      ['the environment to this server on 80', { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: serverIp, port: 80 }, 'Deny'],
      ['the environment to this server over UDP', { direction: 'Outbound', protocol: 'Udp', from: envIp, to: serverIp, port: 53 }, 'Deny'],
    ];

    it.each(flows)('%s', (_label, flow, expected) => {
      expect(decide(rules, vnetSpace, flow)).toMatch(new RegExp(`^${expected} `));
    });

    it('denies the route back to this server before any allow can match', () => {
      const back = rules.filter(
        (r) => r.properties.direction === 'Outbound' && r.properties.destinationAddressPrefix === server,
      );
      expect(back).toHaveLength(1);
      expect(back[0].properties.access).toBe('Deny');
      const lowest = Math.min(
        ...rules.filter((r) => r.properties.direction === 'Outbound').map((r) => r.properties.priority),
      );
      expect(back[0].properties.priority).toBe(lowest);
    });
  });

  describe.each(templates)('%s.bicep with the option on: the backup-age check\'s subnet', (t) => {
    const s = snapshot(`${t}.companion-subnets`);
    const vnetSpace = (byType(s, VNET)[0].properties as { addressSpace: { addressPrefixes: string[] } })
      .addressSpace.addressPrefixes[0];
    const check = subnet(s, 'companion-backup-check');
    const checkNsg = named(s, NSG, 'm365-mcp-companion-backup-check-nsg');
    const registryGroup = named(s, ASG, 'm365-mcp-companion-registry-endpoint');
    const rules = (checkNsg.properties as { securityRules: Rule[] }).securityRules;
    const envRules = (named(s, NSG, 'm365-mcp-companion-nsg').properties as { securityRules: Rule[] })
      .securityRules;

    it('delegates the subnet to a workload profiles environment and puts its own security group on it', () => {
      expect(check.properties.delegations?.map((d) => d.properties.serviceName)).toEqual([
        'Microsoft.App/environments',
      ]);
      expect(check.properties.networkSecurityGroup?.id).toBe(checkNsg.id);
    });

    it('declares exactly these rules', () => {
      const table = rules.map((r) => {
        const p = r.properties;
        const to = p.destinationApplicationSecurityGroups
          ? p.destinationApplicationSecurityGroups.map((g) => g.id.split('/').pop()).join(',')
          : p.destinationAddressPrefix;
        return [p.direction, p.priority, p.access, p.protocol, p.sourceAddressPrefix,
          to, p.destinationPortRanges?.join(',') ?? p.destinationPortRange].join(' ');
      });
      expect(table).toEqual([
        'Inbound 110 Allow * 10.40.6.0/27 10.40.6.0/27 *',
        'Inbound 120 Allow Tcp AzureLoadBalancer 10.40.6.0/27 30000-32767',
        'Inbound 4096 Deny * * * *',
        'Outbound 100 Deny * * 10.40.0.0/23 *',
        'Outbound 101 Deny * * 10.40.4.0/23 *',
        'Outbound 102 Deny * * 10.40.2.0/24 *',
        'Outbound 110 Allow * 10.40.6.0/27 10.40.6.0/27 *',
        'Outbound 120 Allow Tcp 10.40.6.0/27 m365-mcp-companion-registry-endpoint 443',
        'Outbound 130 Allow Tcp 10.40.6.0/27 AzureResourceManager 443',
        'Outbound 140 Allow Tcp 10.40.6.0/27 AzureActiveDirectory 443',
        'Outbound 150 Allow Tcp 10.40.6.0/27 MicrosoftContainerRegistry 443',
        'Outbound 160 Allow Tcp 10.40.6.0/27 AzureFrontDoor.FirstParty 443',
        'Outbound 170 Allow Tcp 10.40.6.0/27 AzureMonitor 443',
        'Outbound 180 Allow * 10.40.6.0/27 168.63.129.16 53',
        'Outbound 4096 Deny * * * *',
      ]);
    });

    it('gives Azure Resource Manager to this subnet and no other', () => {
      expect(envRules.some((r) => r.properties.destinationAddressPrefix === 'AzureResourceManager')).toBe(false);
    });

    const checkIp = '10.40.6.10';
    const checkIp2 = '10.40.6.20';
    const serverIp = '10.40.1.10';
    const envIp = '10.40.4.20';
    const dbIp = '10.40.2.4';
    // The registry's endpoint and another of the companion's endpoints, both
    // in the private endpoint subnet; only the first is in the group.
    const registryIp = '10.40.3.4';
    const storageEndpointIp = '10.40.3.5';
    const elsewhereInVnet = '10.40.200.1';
    const groups = { [registryGroup.id as string]: [registryIp] };

    const flows: [string, Flow, 'Allow' | 'Deny'][] = [
      // In: the platform's own traffic only.
      ['the platform load balancer probing the environment', { direction: 'Inbound', protocol: 'Tcp', from: 'AzureLoadBalancer', to: checkIp, port: 30001 }, 'Allow'],
      ['the environment to itself', { direction: 'Inbound', protocol: 'Tcp', from: checkIp2, to: checkIp, port: 8080 }, 'Allow'],
      ['this server to the check on 443', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: checkIp, port: 443 }, 'Deny'],
      ['the companion\'s environment to the check', { direction: 'Inbound', protocol: 'Tcp', from: envIp, to: checkIp, port: 443 }, 'Deny'],
      ['elsewhere in the network to the check', { direction: 'Inbound', protocol: 'Tcp', from: elsewhereInVnet, to: checkIp, port: 443 }, 'Deny'],
      ['the internet to the check', { direction: 'Inbound', protocol: 'Tcp', from: 'Internet', to: checkIp, port: 443 }, 'Deny'],
      // Out: the registry's endpoint and Azure Resource Manager.
      ['the check to the registry\'s private endpoint on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: registryIp, port: 443 }, 'Allow'],
      ['the check to the registry\'s private endpoint on 80', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: registryIp, port: 80 }, 'Deny'],
      ['the check to another private endpoint on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: storageEndpointIp, port: 443 }, 'Deny'],
      ['the check to Azure Resource Manager on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'AzureResourceManager', port: 443 }, 'Allow'],
      // Out: the platform services.
      ['the check to Entra on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'AzureActiveDirectory', port: 443 }, 'Allow'],
      ['the check to the Microsoft registry on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'MicrosoftContainerRegistry', port: 443 }, 'Allow'],
      ['the check to Azure Monitor on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'AzureMonitor', port: 443 }, 'Allow'],
      ['the check to Azure DNS', { direction: 'Outbound', protocol: 'Udp', from: checkIp, to: '168.63.129.16', port: 53 }, 'Allow'],
      // Nothing of the companion, nothing of this server.
      ['the check to the database on 5432', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: dbIp, port: 5432 }, 'Deny'],
      ['the check to the companion\'s environment on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: envIp, port: 443 }, 'Deny'],
      ['the check to this server on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: serverIp, port: 443 }, 'Deny'],
      ['the check to elsewhere in the network', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: elsewhereInVnet, port: 443 }, 'Deny'],
      // No other internet.
      ['the check to the internet on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'Internet', port: 443 }, 'Deny'],
      ['the check to Microsoft Graph on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'MicrosoftGraph', port: 443 }, 'Deny'],
      ['the check to AzureCloud on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'AzureCloud', port: 443 }, 'Deny'],
      ['the check to Azure Storage on 443', { direction: 'Outbound', protocol: 'Tcp', from: checkIp, to: 'Storage', port: 443 }, 'Deny'],
    ];

    it.each(flows)('%s', (_label, flow, expected) => {
      expect(decide(rules, vnetSpace, flow, groups)).toMatch(new RegExp(`^${expected} `));
    });

    it('denies the database, the companion\'s environment and this server before any allow can match', () => {
      const outbound = rules.filter((r) => r.properties.direction === 'Outbound');
      const firstAllow = Math.min(
        ...outbound.filter((r) => r.properties.access === 'Allow').map((r) => r.properties.priority),
      );
      for (const blocked of ['10.40.0.0/23', '10.40.4.0/23', '10.40.2.0/24']) {
        const deny = outbound.filter((r) => r.properties.destinationAddressPrefix === blocked);
        expect(deny).toHaveLength(1);
        expect(deny[0].properties.access).toBe('Deny');
        expect(deny[0].properties.priority).toBeLessThan(firstAllow);
      }
    });

    it('keeps the check out of the companion\'s environment from that side too', () => {
      const inbound: Flow = { direction: 'Inbound', protocol: 'Tcp', from: checkIp, to: envIp, port: 443 };
      const outbound: Flow = { direction: 'Outbound', protocol: 'Tcp', from: envIp, to: checkIp, port: 443 };
      expect(decide(envRules, vnetSpace, inbound)).toMatch(/^Deny /);
      expect(decide(envRules, vnetSpace, outbound)).toMatch(/^Deny /);
    });
  });

  // ── The evaluation machine's subnet (companionEvaluationSubnet) ──────────────
  // A separate option and a separate module, evaluation-subnet.bicep, deployed
  // as <appName>-evaluation-subnet. The "off" cases are every snapshot above:
  // none of them sets the option, and none of them changed when it arrived.
  const EVAL_MODULE = 'evaluation-subnet';

  it.each(templates)('%s.bicep takes companionEvaluationSubnet as a parameter defaulting to false', (t) => {
    const src = read(`infra/${t}.bicep`);
    expect(src).toMatch(/^param companionEvaluationSubnet bool = false$/m);
    expect(src).toMatch(/^param companionEvaluationPort int = 443$/m);
    expect(src).toMatch(
      /^module evaluationNetwork 'evaluation-subnet\.bicep' = if \(companionEvaluationSubnetActive\) \{$/m,
    );
    expect(src).toMatch(
      /^var companionEvaluationSubnetActive = companionEvaluationSubnet \? \(zoneRedundant \? true : fail\('[^']+'\)\) : false$/m,
    );
  });

  it.each(templates)('the %s snapshots leave companionEvaluationSubnet off everywhere but its own case', (t) => {
    for (const off of ['default', 'zone-redundant', 'companion-subnets', 'sync-copy']) {
      expect(read(`infra/snapshots/${t}.${off}.bicepparam`)).not.toMatch(/companionEvaluation/);
    }
    const on = read(`infra/snapshots/${t}.evaluation-subnet.bicepparam`);
    expect(on).toMatch(/^param companionEvaluationSubnet = true$/m);
    expect(on).not.toMatch(/companionSubnets/);
  });

  describe.each(templates)('%s.bicep with the evaluation subnet on', (t) => {
    const s = snapshot(`${t}.evaluation-subnet`);
    const off = snapshot(`${t}.zone-redundant`);
    const vnetSpace = (byType(s, VNET)[0].properties as { addressSpace: { addressPrefixes: string[] } })
      .addressSpace.addressPrefixes[0];
    const evalSubnet = subnet(s, 'companion-evaluation');
    const evalNsg = named(s, NSG, 'm365-mcp-companion-evaluation-nsg');
    const rules = (evalNsg.properties as { securityRules: Rule[] }).securityRules;

    it('adds nothing but its security group and one subnet, and no output', () => {
      const stripped = s.predictedResources
        .filter((r) => r.type !== NSG)
        .map((r) =>
          r.type === VNET
            ? {
                ...r,
                properties: {
                  ...r.properties,
                  subnets: subnetsOf(s).filter((x) => x.name !== 'companion-evaluation'),
                },
              }
            : r,
        );
      expect(stripped).toEqual(off.predictedResources);
      expect(byType(s, NSG)).toEqual([evalNsg]);
      expect(s.outputs).toEqual(off.outputs);
    });

    it('places the subnet in a free range of the network, clear of every companion subnet', () => {
      const prefix = evalSubnet.properties.addressPrefix;
      expect(prefix).toBe('10.40.6.32/27');
      expect(inside(prefix, vnetSpace)).toBe(true);
      for (const other of subnetsOf(snapshot(`${t}.companion-subnets`))) {
        expect(overlaps(prefix, other.properties.addressPrefix)).toBe(false);
      }
    });

    it('leaves the subnet undelegated, so a virtual machine can go on it, behind its own security group', () => {
      expect(evalSubnet.properties.delegations).toBeUndefined();
      expect(evalSubnet.properties.networkSecurityGroup?.id).toBe(evalNsg.id);
    });

    it('deploys the module as its own snapshot evaluates it, and the module outputs the ids', () => {
      const m = snapshot(EVAL_MODULE);
      expect(byType(m, NSG)).toEqual(byType(s, NSG));
      const vnetId = byType(s, VNET)[0].id as string;
      expect(m.outputs).toEqual({
        subnetId: `${vnetId}/subnets/companion-evaluation`,
        networkSecurityGroupId: evalNsg.id,
      });
    });

    it('declares exactly these rules', () => {
      const table = rules.map((r) => {
        const p = r.properties;
        return [p.direction, p.priority, p.access, p.protocol, p.sourceAddressPrefix,
          p.destinationAddressPrefix, p.destinationPortRanges?.join(',') ?? p.destinationPortRange].join(' ');
      });
      expect(table).toEqual([
        'Inbound 100 Allow Tcp 10.40.0.0/23 10.40.6.32/27 443',
        'Inbound 4096 Deny * * * *',
        'Outbound 100 Deny * * VirtualNetwork *',
        'Outbound 110 Allow Tcp 10.40.6.32/27 Internet 80,443',
        'Outbound 120 Allow * 10.40.6.32/27 168.63.129.16 53',
        'Outbound 4096 Deny * * * *',
      ]);
    });

    const evalIp = '10.40.6.40';
    const evalIp2 = '10.40.6.50';
    const serverIp = '10.40.1.10';
    const envIp = '10.40.4.20';
    const dbIp = '10.40.2.4';
    const peIp = '10.40.3.4';
    const checkIp = '10.40.6.10';
    const elsewhereInVnet = '10.40.200.1';

    const flows: [string, Flow, 'Allow' | 'Deny'][] = [
      // In: the one port, from this server's subnet.
      ['this server to the machine on the port', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: evalIp, port: 443 }, 'Allow'],
      ['this server to the machine on 22', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: evalIp, port: 22 }, 'Deny'],
      ['this server to the machine on 80', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: evalIp, port: 80 }, 'Deny'],
      ['this server to the machine over UDP', { direction: 'Inbound', protocol: 'Udp', from: serverIp, to: evalIp, port: 443 }, 'Deny'],
      ['the companion\'s environment to the machine', { direction: 'Inbound', protocol: 'Tcp', from: envIp, to: evalIp, port: 443 }, 'Deny'],
      ['the backup-age check to the machine', { direction: 'Inbound', protocol: 'Tcp', from: checkIp, to: evalIp, port: 443 }, 'Deny'],
      ['another machine in the subnet', { direction: 'Inbound', protocol: 'Tcp', from: evalIp2, to: evalIp, port: 443 }, 'Deny'],
      ['elsewhere in the network to the machine', { direction: 'Inbound', protocol: 'Tcp', from: elsewhereInVnet, to: evalIp, port: 443 }, 'Deny'],
      ['the internet to the machine on 443', { direction: 'Inbound', protocol: 'Tcp', from: 'Internet', to: evalIp, port: 443 }, 'Deny'],
      ['the internet to the machine on 22', { direction: 'Inbound', protocol: 'Tcp', from: 'Internet', to: evalIp, port: 22 }, 'Deny'],
      ['the platform load balancer to the machine', { direction: 'Inbound', protocol: 'Tcp', from: 'AzureLoadBalancer', to: evalIp, port: 30001 }, 'Deny'],
      // Out: the internet, on 443 and 80, and Azure DNS.
      ['the machine to the internet on 443', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: 'Internet', port: 443 }, 'Allow'],
      ['the machine to the internet on 80', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: 'Internet', port: 80 }, 'Allow'],
      ['the machine to Azure DNS', { direction: 'Outbound', protocol: 'Udp', from: evalIp, to: '168.63.129.16', port: 53 }, 'Allow'],
      ['the machine to the internet on 22', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: 'Internet', port: 22 }, 'Deny'],
      ['the machine to the internet over UDP', { direction: 'Outbound', protocol: 'Udp', from: evalIp, to: 'Internet', port: 443 }, 'Deny'],
      // Out: nothing in the network.
      ['the machine to this server\'s private address on 443', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: serverIp, port: 443 }, 'Deny'],
      ['the machine to the companion\'s environment', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: envIp, port: 443 }, 'Deny'],
      ['the machine to the companion\'s database', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: dbIp, port: 5432 }, 'Deny'],
      ['the machine to a private endpoint', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: peIp, port: 443 }, 'Deny'],
      ['the machine to another machine in the subnet', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: evalIp2, port: 443 }, 'Deny'],
      ['the machine to elsewhere in the network', { direction: 'Outbound', protocol: 'Tcp', from: evalIp, to: elsewhereInVnet, port: 443 }, 'Deny'],
    ];

    it.each(flows)('%s', (_label, flow, expected) => {
      expect(decide(rules, vnetSpace, flow)).toMatch(new RegExp(`^${expected} `));
    });

    it('keeps the companion\'s environment and the backup-age check off the machine from their side too', () => {
      const c = snapshot(`${t}.companion-subnets`);
      const cSpace = (byType(c, VNET)[0].properties as { addressSpace: { addressPrefixes: string[] } })
        .addressSpace.addressPrefixes[0];
      for (const [name, from] of [
        ['m365-mcp-companion-nsg', envIp],
        ['m365-mcp-companion-backup-check-nsg', checkIp],
      ]) {
        const groupRules = (named(c, NSG, name).properties as { securityRules: Rule[] }).securityRules;
        const flow: Flow = { direction: 'Outbound', protocol: 'Tcp', from, to: evalIp, port: 443 };
        expect(decide(groupRules, cSpace, flow)).toMatch(/^Deny /);
      }
    });

    it('denies the network before any allow can match', () => {
      const outbound = rules.filter((r) => r.properties.direction === 'Outbound');
      const deny = outbound.filter((r) => r.properties.destinationAddressPrefix === 'VirtualNetwork');
      expect(deny).toHaveLength(1);
      expect(deny[0].properties.access).toBe('Deny');
      expect(deny[0].properties.priority).toBe(Math.min(...outbound.map((r) => r.properties.priority)));
    });
  });

  it('fails the deployment when asked for the subnets without the virtual network', () => {
    for (const t of templates) {
      expect(read(`infra/${t}.bicep`)).toMatch(
        /^var companionSubnetsActive = companionSubnets \? \(zoneRedundant \? true : fail\('[^']+'\)\) : false$/m,
      );
    }
  });
});
