/**
 * Companion subnets invariant.
 *
 * With `companionSubnets=true` (and `zoneRedundant=true`, which creates the
 * virtual network) both templates add three subnets for a companion service
 * run beside this server, and security rules on the first of them
 * (docs/zone-redundancy.md, Subnets for a companion service). Off by default,
 * and off must deploy exactly what the templates deployed before the option
 * existed.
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
    destinationAddressPrefix: string;
    destinationPortRange: string;
  };
}

const snapshot = (name: string): Snapshot =>
  JSON.parse(read(`infra/snapshots/${name}.snapshot.json`)) as Snapshot;

const VNET = 'Microsoft.Network/virtualNetworks';
const NSG = 'Microsoft.Network/networkSecurityGroups';
const COMPANION_OUTPUTS = [
  'companionEnvironmentSubnetId',
  'companionDatabaseSubnetId',
  'companionPrivateEndpointSubnetId',
];

const byType = (s: Snapshot, type: string): Resource[] =>
  s.predictedResources.filter((r) => r.type === type);
const subnetsOf = (s: Snapshot): Subnet[] => {
  const [vnet] = byType(s, VNET);
  return (vnet.properties as { subnets: Subnet[] }).subnets;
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
// network's space, Internet any address outside it.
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

function decide(rules: Rule[], vnetSpace: string, flow: Flow): string {
  const addressMatches = (rulePrefix: string, address: string): boolean => {
    if (rulePrefix === '*') return true;
    if (isCidr(rulePrefix)) return isCidr(address) && inside(address, rulePrefix);
    if (rulePrefix === 'VirtualNetwork') return isCidr(address) && inside(address, vnetSpace);
    if (rulePrefix === 'Internet') return address === 'Internet';
    return rulePrefix === address;
  };
  const portMatches = (spec: string): boolean => {
    if (spec === '*') return true;
    const [lo, hi] = spec.split('-').map(Number);
    return flow.port >= lo && flow.port <= (hi ?? lo);
  };
  const match = [...rules, ...AZURE_DEFAULTS]
    .filter((r) => r.properties.direction === flow.direction)
    .filter((r) => r.properties.protocol === '*' || r.properties.protocol === flow.protocol)
    .filter((r) => addressMatches(r.properties.sourceAddressPrefix, flow.from))
    .filter((r) => addressMatches(r.properties.destinationAddressPrefix, flow.to))
    .filter((r) => portMatches(r.properties.destinationPortRange))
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

    it('outputs empty subnet ids', () => {
      for (const off of ['default', 'zone-redundant']) {
        const { outputs } = snapshot(`${t}.${off}`);
        for (const key of COMPANION_OUTPUTS) expect(outputs[key]).toBe('');
      }
    });

    it('adds nothing but the security group, three subnets and three outputs when turned on', () => {
      // Take the option's additions back out of the "on" snapshot: what is left
      // has to be the "off" snapshot, resource for resource and output for
      // output.
      const on = snapshot(`${t}.companion-subnets`);
      const off = snapshot(`${t}.zone-redundant`);
      const stripped = on.predictedResources
        .filter((r) => r.type !== NSG)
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
      const otherOutputs = (s: Snapshot): Record<string, unknown> =>
        Object.fromEntries(Object.entries(s.outputs).filter(([k]) => !COMPANION_OUTPUTS.includes(k)));
      expect(otherOutputs(on)).toEqual(otherOutputs(off));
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
    const [nsg] = byType(s, NSG);
    const rules = (nsg.properties as { securityRules: Rule[] }).securityRules;

    it('places the three subnets in free ranges of the network', () => {
      const prefixes = [server, env, db, pe].map((x) =>
        typeof x === 'string' ? x : x.properties.addressPrefix,
      );
      expect(prefixes).toEqual(['10.40.0.0/23', '10.40.4.0/23', '10.40.2.0/24', '10.40.3.0/24']);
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
      expect(env.properties.delegations).toBeUndefined();
      expect(pe.properties.delegations).toBeUndefined();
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

    it('outputs the three subnet ids', () => {
      const vnetId = byType(s, VNET)[0].id as string;
      expect(s.outputs.companionEnvironmentSubnetId).toBe(`${vnetId}/subnets/companion-apps`);
      expect(s.outputs.companionDatabaseSubnetId).toBe(`${vnetId}/subnets/companion-database`);
      expect(s.outputs.companionPrivateEndpointSubnetId).toBe(
        `${vnetId}/subnets/companion-private-endpoints`,
      );
    });

    it('declares exactly these rules', () => {
      const table = rules.map((r) => {
        const p = r.properties;
        return [p.direction, p.priority, p.access, p.protocol, p.sourceAddressPrefix,
          p.destinationAddressPrefix, p.destinationPortRange].join(' ');
      });
      expect(table).toEqual([
        'Inbound 100 Allow Tcp 10.40.0.0/23 10.40.4.0/23 443',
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
      ['this server to the environment on 80', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: envIp, port: 80 }, 'Deny'],
      ['this server to the environment on 5432', { direction: 'Inbound', protocol: 'Tcp', from: serverIp, to: envIp, port: 5432 }, 'Deny'],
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

  it('fails the deployment when asked for the subnets without the virtual network', () => {
    for (const t of templates) {
      expect(read(`infra/${t}.bicep`)).toMatch(
        /^var companionSubnetsActive = companionSubnets \? \(zoneRedundant \? true : fail\('[^']+'\)\) : false$/m,
      );
    }
  });
});
