/**
 * The template check that keeps the sync copy's identity off the answering app.
 *
 * scripts/sync-identity-check.js runs in CI against infra/. These tests run the
 * same function against the real templates, which must pass, and against
 * copies broken in each way the check exists to catch, which must fail with a
 * message naming the problem. A check that passes everything would pass the
 * first half on its own; the second half is what shows it can fail.
 */
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'fs';
import { tmpdir } from 'os';
import { join } from 'path';

interface Check {
  checkTemplates: (files: Record<string, string>) => string[];
  checkSnapshots: (snapshots: Record<string, Snapshot>) => string[];
  readInfra: (dir: string) => Record<string, string>;
  readSnapshots: (dir: string) => Record<string, Snapshot>;
  distinct: (a: string, b: string) => boolean;
  checkTableList: (list: unknown) => string[];
}
// A snapshot is Bicep's JSON, edited freely below.
type Resource = Record<string, any>;
interface Snapshot {
  predictedResources: Resource[];
  [key: string]: unknown;
}

const { checkTemplates, checkSnapshots, checkTableList, readInfra, readSnapshots, distinct } = require('../../scripts/sync-identity-check.js') as Check;

const root = join(__dirname, '..', '..');
const real = readInfra(join(root, 'infra'));
const ANSWERING = ['main.bicep', 'container-app.bicep'];

/** The real templates with one file edited. Fails the test if the edit did not apply. */
function withEdit(file: string, from: string | RegExp, to: string): Record<string, string> {
  const before = real[file];
  expect(before).toBeDefined();
  const after = before.replace(from, to);
  expect(after).not.toBe(before);
  return { ...real, [file]: after };
}

const ANSWERING_IDENTITIES = /(userAssignedIdentities: \{\n\s*'\$\{acrPullIdentity\.id\}': \{\}\n\s*'\$\{runtimeIdentity\.id\}': \{\})/;
const SYNC_IDENTITY_DECL = `
resource syncIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '\${appName}-sync'
  location: location
}
`;
const SYNC_IDENTITY_EXISTING = `
resource borrowed 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' existing = {
  name: '\${appName}-sync'
}
`;
const GRAPH_GRANT = (principal: string): string => `
extension microsoftGraphV1

resource graphGrant 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  appRoleId: '883ea226-0bf2-4a8f-9f9d-92c9162a727d'
  principalId: ${principal}
  resourceId: '00000000-0000-0000-0000-000000000000'
}
`;

describe('sync identity check', () => {
  it('passes on the templates in infra/', () => {
    expect(checkTemplates(real)).toEqual([]);
  });

  it('finds the sync module and both answering templates', () => {
    expect(Object.keys(real)).toEqual(expect.arrayContaining(['sync-copy.bicep', ...ANSWERING]));
  });

  describe.each(ANSWERING)('fails when %s', (file) => {
    it('attaches the sync identity to the answering app', () => {
      const files = withEdit(file, ANSWERING_IDENTITIES, `$1\n      '\${syncIdentity.id}': {}`);
      files[file] += SYNC_IDENTITY_DECL;
      const problems = checkTemplates(files);
      expect(problems).toEqual(
        expect.arrayContaining([
          expect.stringMatching(new RegExp(`^${file}: .*carries identity '\\$\\{syncIdentity\\.id\\}'`)),
          expect.stringMatching(new RegExp(`^${file}: .*declares or references a sync identity`)),
        ]),
      );
    });

    it('attaches the sync identity through an existing reference under another name', () => {
      const files = withEdit(file, ANSWERING_IDENTITIES, `$1\n      '\${borrowed.id}': {}`);
      files[file] += SYNC_IDENTITY_EXISTING;
      const problems = checkTemplates(files);
      expect(problems.some((p) => p.includes("declares or references a sync identity ('borrowed')"))).toBe(true);
      expect(problems.some((p) => p.includes("carries identity '${borrowed.id}'"))).toBe(true);
    });

    it('declares the answering app with a resource type in another case', () => {
      // Azure types are case-insensitive and Bicep compiles this; the review
      // repro, which an exact type comparison skipped entirely.
      const lowered = withEdit(file, /'Microsoft\.App\/containerApps@/, "'microsoft.app/containerapps@");
      const files = {
        ...lowered,
        [file]: lowered[file].replace(ANSWERING_IDENTITIES, `$1\n      '\${resourceId('Microsoft.ManagedIdentity/userAssignedIdentities', '\${appName}-sync')}': {}`),
      };
      expect(files[file]).not.toBe(lowered[file]);
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/carries identity '\$\{resourceId\(/)]);
    });

    it('spells a property key in another case', () => {
      const files = withEdit(file, ANSWERING_IDENTITIES, `$1\n      '\${someOtherIdentity.id}': {}`);
      const upper = { ...files, [file]: files[file].replace(/(\n\s*)userAssignedIdentities: \{\n\s*'\$\{acrPullIdentity/, '$1UserAssignedIdentities: {\n      \'${acrPullIdentity') };
      expect(upper[file]).not.toBe(files[file]);
      expect(checkTemplates(upper)).toEqual([expect.stringMatching(/carries identity '\$\{someOtherIdentity\.id\}'/)]);
    });

    it('attaches any identity beyond the two it has', () => {
      const files = withEdit(file, ANSWERING_IDENTITIES, `$1\n      '\${someOtherIdentity.id}': {}`);
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/carries identity '\$\{someOtherIdentity\.id\}'/)]);
    });

    it('pulls its image or resolves a secret with another identity', () => {
      const files = withEdit(file, /identity: acrPullIdentity\.id {2}\/\/ user-assigned/, 'identity: syncCopyIdentityId  // user-assigned');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/uses identity 'syncCopyIdentityId'/)]);
    });

    it('reads the sync identity back from the module', () => {
      const files = withEdit(file, /^output containerAppPrincipalId/m, 'output leaked string = syncCopyApp.outputs.identityPrincipalId\noutput containerAppPrincipalId');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/reads the sync identity back from the module \(identityPrincipalId\)/)]);
    });

    it('grants a Graph application permission to the answering app', () => {
      const files = { ...real, [file]: real[file] + GRAPH_GRANT('containerApp.identity.principalId') };
      const problems = checkTemplates(files);
      expect(problems.length).toBeGreaterThan(0);
      for (const p of problems) expect(p).toMatch(new RegExp(`^${file}: grants or declares a Graph application permission`));
      expect(problems.some((p) => p.includes('Microsoft Graph Bicep resource'))).toBe(true);
      expect(problems.some((p) => p.includes('Microsoft Graph Bicep extension'))).toBe(true);
      expect(problems.some((p) => p.includes('app role assignment'))).toBe(true);
    });

    it("names Graph's app id, as an app registration's required access would", () => {
      const files = { ...real, [file]: `${real[file]}\nvar graphResource = '00000003-0000-0000-c000-000000000000'\n` };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/Microsoft Graph's app id/)]);
    });

    it('runs a deployment script', () => {
      const files = {
        ...real,
        [file]: `${real[file]}\nresource grant 'Microsoft.Resources/deploymentScripts@2023-08-01' = {\n  name: 'grant'\n  location: location\n  kind: 'AzureCLI'\n}\n`,
      };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/deployment script 'grant'/)]);
    });

    // The allowed symbols are only names. These prove the check
    // follows them to what they declare, and holds the set exactly.
    it('renames the runtime identity to the sync identity when syncCopy is on', () => {
      const files = withEdit(file, "name: '${appName}-runtime'", "name: syncCopy ? '${appName}-sync' : '${appName}-runtime'");
      expect(checkTemplates(files)).toEqual([
        expect.stringMatching(new RegExp(`^${file}: line \\d+: 'runtimeIdentity' is named syncCopy \\? .*expected exactly '\\$\\{appName\\}-runtime'`)),
      ]);
    });

    it('names the image-pull identity anything but its own name', () => {
      const files = withEdit(file, "name: '${appName}-acr-pull'", "name: '${appName}-acr-pull-sync'");
      expect(checkTemplates(files)).toEqual(
        expect.arrayContaining([expect.stringMatching(/'acrPullIdentity' is named '\$\{appName\}-acr-pull-sync', expected exactly/)]),
      );
    });

    it('declares the runtime identity conditionally, in a loop, or as an existing reference', () => {
      const decl = "resource runtimeIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' =";
      expect(checkTemplates(withEdit(file, `${decl} {`, `${decl} if (!syncCopy) {`))).toEqual([expect.stringMatching(/'runtimeIdentity' is conditional/)]);
      const loop = withEdit(file, `${decl} {`, `${decl} [for i in range(0, 1): {`);
      loop[file] = loop[file].replace(/(name: '\$\{appName\}-runtime'\n\s*location: location\n)\}/, '$1}]');
      expect(checkTemplates(loop)).toEqual(expect.arrayContaining([expect.stringMatching(/'runtimeIdentity' is declared in a loop/)]));
      expect(checkTemplates(withEdit(file, `${decl} {`, `${decl.replace(' =', ' existing =')} {`))).toEqual(
        expect.arrayContaining([expect.stringMatching(/'runtimeIdentity' is an 'existing' reference/)]),
      );
    });

    it('declares the runtime identity in another scope', () => {
      const files = withEdit(file, "name: '${appName}-runtime'\n  location: location", "name: '${appName}-runtime'\n  scope: resourceGroup('elsewhere')\n  location: location");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/'runtimeIdentity' sets a scope/)]);
    });

    it('does not declare the runtime identity it names', () => {
      const files = withEdit(file, 'resource runtimeIdentity ', 'resource runtimeIdentityRenamed ');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/'runtimeIdentity' must be declared exactly once in this file, found 0/)]);
    });

    it('drops one of its own identities', () => {
      const files = withEdit(file, /\n\s*'\$\{runtimeIdentity\.id\}': \{\}(?=\n\s*\}\n\s*\})/, '');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/does not carry identity '\$\{runtimeIdentity\.id\}'/)]);
    });

    it('lists one of its own identities twice', () => {
      const files = withEdit(file, ANSWERING_IDENTITIES, `$1\n      '\${runtimeIdentity.id}': {}`);
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/lists identity '\$\{runtimeIdentity\.id\}' 2 times/)]);
    });

    it('has no identity block, or another identity type', () => {
      expect(checkTemplates(withEdit(file, "type: 'SystemAssigned, UserAssigned'", "type: 'SystemAssigned'"))).toEqual([
        expect.stringMatching(/identity type 'SystemAssigned', expected 'SystemAssigned, UserAssigned'/),
      ]);
      const noBlock = withEdit(file, /\n {2}identity: \{\n\s*type: 'SystemAssigned, UserAssigned'\n\s*userAssignedIdentities: \{\n(\s*'[^']*': \{\}\n)+\s*\}\n\s*\}/, '');
      expect(checkTemplates(noBlock)).toEqual(expect.arrayContaining([expect.stringMatching(/has no identity block/)]));
    });

    it('passes the sync copy any image-pull identity but acrPullIdentity', () => {
      const files = withEdit(file, 'acrPullIdentityId: acrPullIdentity.id', 'acrPullIdentityId: runtimeIdentity.id');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/the sync copy is passed acrPullIdentityId: runtimeIdentity\.id, expected exactly acrPullIdentity\.id/)]);
    });

    it('deploys the sync copy without passing the image-pull identity', () => {
      const files = withEdit(file, /\n\s*acrPullIdentityId: acrPullIdentity\.id/, '');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/the sync copy is passed acrPullIdentityId: \(nothing\)/)]);
    });

    it('deploys the sync copy without the option, or with it on by default', () => {
      expect(checkTemplates(withEdit(file, "module syncCopyApp 'sync-copy.bicep' = if (syncCopy) {", "module syncCopyApp 'sync-copy.bicep' = {"))).toEqual([
        expect.stringMatching(/deployed without 'if \(syncCopy\)'/),
      ]);
      expect(checkTemplates(withEdit(file, 'param syncCopy bool = false', 'param syncCopy bool = true'))).toEqual([
        expect.stringMatching(/'param syncCopy bool = false' is missing/),
      ]);
    });
  });

  // The rules hold in every template the deployment can reach, not just the
  // files at the top of infra/. Each case here is a way to deploy something
  // from a file the check would otherwise not read.
  describe.each(ANSWERING)('reaching beyond the checked templates from %s', (file) => {
    const NESTED = 'modules/graph-grant.bicep';
    const callModule = (target: string): string => `
module grant '${target}' = {
  name: 'grant'
  params: {
    principalId: runtimeIdentity.properties.principalId
  }
}
`;
    const NESTED_GRANT = `param principalId string\n${GRAPH_GRANT('principalId')}`;

    it('fails when a nested module grants Graph to the answering identity', () => {
      const files = { ...real, [file]: real[file] + callModule(NESTED), [NESTED]: NESTED_GRANT };
      const problems = checkTemplates(files);
      expect(problems.length).toBeGreaterThan(0);
      expect(problems).toEqual(expect.arrayContaining([expect.stringMatching(/^modules\/graph-grant\.bicep: grants or declares a Graph application permission/)]));
    });

    it('fails when the grant is two modules down', () => {
      const files = {
        ...real,
        [file]: real[file] + callModule(NESTED),
        [NESTED]: `param principalId string\nmodule deeper 'deeper/grant.bicep' = {\n  name: 'deeper'\n  params: {\n    principalId: principalId\n  }\n}\n`,
        'modules/deeper/grant.bicep': NESTED_GRANT,
      };
      const problems = checkTemplates(files);
      expect(problems).toEqual(expect.arrayContaining([expect.stringMatching(/^modules\/deeper\/grant\.bicep: grants or declares a Graph application permission/)]));
      expect(problems.every((p) => p.startsWith('modules/deeper/grant.bicep: '))).toBe(true);
    });

    it('fails when a module names a file the check was not given', () => {
      const files = { ...real, [file]: real[file] + callModule(NESTED) };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(new RegExp(`^${file}: line \\d+: module 'grant' is 'modules/graph-grant\\.bicep', which is not among the checked templates`))]);
    });

    it.each([
      ['a registry module', 'br:example.azurecr.io/bicep/modules/grant:v1'],
      ['a registry alias', 'br/public:avm/res/grant:0.1.0'],
      ['a template spec', 'ts:00000000-0000-0000-0000-000000000000/rg/grant:v1'],
      ['a path outside infra/', '../scripts/grant.bicep'],
      ['a URL', 'https://example.com/grant.bicep'],
    ])('fails on %s', (_what, target) => {
      const files = { ...real, [file]: real[file] + callModule(target) };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/module 'grant' comes from .*not a local file under infra\//)]);
    });

    it('fails on an ARM JSON module', () => {
      const files = { ...real, [file]: real[file] + callModule('modules/grant.json') };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/module 'grant' is 'modules\/grant\.json', not a Bicep file/)]);
    });

    it.each(['deployments', 'templateSpecs', 'deploymentStacks'])('fails on a Microsoft.Resources/%s resource', (type) => {
      const files = {
        ...real,
        [file]: `${real[file]}\nresource grant 'Microsoft.Resources/${type}@2022-09-01' = {\n  name: 'grant'\n  properties: {\n    mode: 'Incremental'\n    templateLink: {\n      uri: 'https://example.com/grant.json'\n    }\n  }\n}\n`,
      };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(new RegExp(`Microsoft\\.Resources/${type} resource 'grant'; it deploys a template the check does not read`))]);
    });

    it('fails on an import from a file the check was not given', () => {
      const files = { ...real, [file]: `import { grantTo } from 'modules/shared.bicep'\n${real[file]}` };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/line 1: imports from 'modules\/shared\.bicep', which is not among the checked templates/)]);
    });

    it('allows an import from a checked file, and checks that file', () => {
      const shared = 'modules/shared.bicep';
      expect(checkTemplates({ ...real, [file]: `import { x } from '${shared}'\n${real[file]}`, [shared]: '@export()\nvar x = 1\n' })).toEqual([]);
      expect(checkTemplates({ ...real, [file]: `import { x } from '${shared}'\n${real[file]}`, [shared]: "@export()\nvar x = '00000003-0000-0000-c000-000000000000'\n" })).toEqual([
        expect.stringMatching(/^modules\/shared\.bicep: .*Microsoft Graph's app id/),
      ]);
    });

    it('fails on any Bicep extension, not only the Graph one', () => {
      const files = { ...real, [file]: `extension kubernetes with {\n  kubeConfig: 'x'\n  namespace: 'default'\n}\n${real[file]}` };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/line 1: 'extension kubernetes with \{'; a Bicep extension reaches an API outside Azure Resource Manager/)]);
    });

    it('fails on the Graph extension under its older import and provider spellings', () => {
      for (const stmt of ["import 'microsoftGraph@1.0.0'", "provider 'br:mcr.microsoft.com/bicep/extensions/microsoftgraph/v1.0:0.1.8-preview'"]) {
        const problems = checkTemplates({ ...real, [file]: `${stmt}\n${real[file]}` });
        expect(problems).toEqual([expect.stringMatching(/grants or declares a Graph application permission \(the Microsoft Graph Bicep extension\)/)]);
      }
    });
  });

  // Bicep and ARM compare resource types case-insensitively, so each type the
  // check looks for has to be caught under any spelling Bicep accepts.
  describe('resource types in any case', () => {
    const DEPLOYMENT = (type: string): string => `
resource nested '${type}@2022-09-01' = {
  name: 'nested'
  properties: {
    mode: 'Incremental'
    templateLink: {
      uri: 'https://example.com/grant.json'
    }
  }
}
`;

    it.each(['microsoft.resources/deployments', 'MICROSOFT.RESOURCES/DEPLOYMENTS', 'Microsoft.Resources/Deployments'])(
      'refuses a deployment resource spelled %s',
      (type) => {
        const files = { ...real, 'main.bicep': real['main.bicep'] + DEPLOYMENT(type) };
        expect(checkTemplates(files)).toEqual([expect.stringMatching(/^main\.bicep: line \d+: .* resource 'nested'; it deploys a template the check does not read/i)]);
      },
    );

    it('refuses a lowercase deployment resource inside a nested module', () => {
      const files = {
        ...real,
        'main.bicep': `${real['main.bicep']}\nmodule wrapper 'modules/wrapper.bicep' = {\n  name: 'wrapper'\n}\n`,
        'modules/wrapper.bicep': DEPLOYMENT('microsoft.resources/deployments'),
      };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/^modules\/wrapper\.bicep: line \d+: microsoft\.resources\/deployments resource 'nested'/)]);
    });

    it('refuses a deployment script in a lowercase spelling', () => {
      const files = {
        ...real,
        'main.bicep': `${real['main.bicep']}\nresource grant 'microsoft.resources/deploymentscripts@2023-08-01' = {\n  name: 'grant'\n  location: location\n  kind: 'AzureCLI'\n}\n`,
      };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/deployment script 'grant'/)]);
    });

    it('finds the sync identity declared in a lowercase spelling', () => {
      const files = { ...real, 'main.bicep': real['main.bicep'] + SYNC_IDENTITY_DECL.replace('Microsoft.ManagedIdentity/userAssignedIdentities', 'microsoft.managedidentity/userassignedidentities') };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/^main\.bicep: line \d+: declares or references a sync identity \('syncIdentity'\)/)]);
    });

    it('holds a Container App in a lowercase spelling to the answering rules', () => {
      const files = {
        ...real,
        'main.bicep': `${real['main.bicep']}\nresource extra 'microsoft.app/containerapps@2024-03-01' = {\n  name: 'extra'\n  location: location\n  properties: {}\n}\n`,
      };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/Container App 'extra' has no identity block/)]);
    });

    it('finds a Graph resource in a lowercase spelling', () => {
      const files = { ...real, 'main.bicep': `${real['main.bicep']}\nresource app 'microsoft.graph/applications@v1.0' = {\n  displayName: 'x'\n}\n` };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/^main\.bicep: grants or declares a Graph application permission \(a Microsoft Graph Bicep resource\)/)]);
    });

    it('finds required resource access in any case', () => {
      const files = { ...real, 'main.bicep': `${real['main.bicep']}\nvar access = {\n  RequiredResourceAccess: []\n}\n` };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/^main\.bicep: grants or declares a Graph application permission \(required resource access on an app registration\)/)]);
    });
  });

  it('reads every .bicep file under infra/, at any depth', () => {
    const dir = mkdtempSync(join(tmpdir(), 'sync-identity-'));
    try {
      mkdirSync(join(dir, 'modules', 'deeper'), { recursive: true });
      writeFileSync(join(dir, 'main.bicep'), 'a');
      writeFileSync(join(dir, 'modules', 'grant.bicep'), 'b');
      writeFileSync(join(dir, 'modules', 'deeper', 'grant.bicep'), 'c');
      writeFileSync(join(dir, 'modules', 'grant.json'), '{}');
      expect(readInfra(dir)).toEqual({ 'main.bicep': 'a', 'modules/grant.bicep': 'b', 'modules/deeper/grant.bicep': 'c' });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('ignores a Graph term in a comment', () => {
    const files = { ...real, 'main.bicep': `${real['main.bicep']}\n// No appRoleAssignedTo or Microsoft.Graph/ resource here.\n/* 00000003-0000-0000-c000-000000000000 */\n` };
    expect(checkTemplates(files)).toEqual([]);
  });

  describe('the sync module', () => {
    const file = 'sync-copy.bicep';

    it('may grant Graph to the sync identity', () => {
      const files = { ...real, [file]: real[file] + GRAPH_GRANT('syncIdentity.properties.principalId') };
      expect(checkTemplates(files)).toEqual([]);
    });

    it('may not grant Graph to anything else', () => {
      const files = { ...real, [file]: real[file] + GRAPH_GRANT('someoneElse.properties.principalId') };
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/Graph resource 'graphGrant' is not granted to syncIdentity/)]);
    });

    it('fails with an ingress', () => {
      const files = withEdit(file, "activeRevisionsMode: 'Single'", "activeRevisionsMode: 'Single'\n      ingress: {\n        external: false\n        targetPort: 8080\n      }");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/has an ingress/)]);
    });

    it('fails with a secret beside the grant settings', () => {
      const files = withEdit(file, "      secrets: [\n", "      secrets: [\n        { name: 'azure-client-secret', value: 'x' }\n");
      expect(checkTemplates(files)).toEqual(
        expect.arrayContaining([
          expect.stringMatching(/carries 3 secrets; it may carry only mcp-index-grant-key, mcp-index-grant-client-secret/),
          expect.stringMatching(/carries a secret value/),
          expect.stringMatching(/secret 'azure-client-secret' is not one of/),
        ]),
      );
    });

    it('fails without the grant client secret', () => {
      const files = withEdit(file, /\n\s*\{\n\s*name: 'mcp-index-grant-client-secret'[\s\S]*?\n\s*\}/, '');
      expect(checkTemplates(files)).toEqual(expect.arrayContaining([expect.stringMatching(/carries 1 secrets; it may carry only mcp-index-grant-key, mcp-index-grant-client-secret/)]));
    });

    it('fails when the grant client secret is read with the Graph identity', () => {
      const files = withEdit(file, /(name: 'mcp-index-grant-client-secret'\n[^\n]*\n\s*identity: )syncStorageIdentity\.id/, '$1syncIdentity.id');
      expect(checkTemplates(files)).toEqual(expect.arrayContaining([expect.stringMatching(/secret 'mcp-index-grant-client-secret' is not read with syncStorageIdentity/)]));
    });

    it('fails when the grant client secret reference points at another secret', () => {
      const files = withEdit(file, 'keyVaultUrl: grantClientSecretSecret.properties.secretUriWithVersion', 'keyVaultUrl: grantKeySecret.properties.secretUriWithVersion');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/'mcp-index-grant-client-secret' does not reference grantClientSecretSecret\.properties\.secretUriWithVersion/)]);
    });

    it('fails when the grant client secret is bound to another setting', () => {
      const files = withEdit(file, "{ name: 'MCP_INDEX_GRANT_CLIENT_SECRET', secretRef", "{ name: 'AZURE_CLIENT_SECRET', secretRef");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/does not bind MCP_INDEX_GRANT_CLIENT_SECRET to 'mcp-index-grant-client-secret'/)]);
    });

    it('fails when the grant client secret is named for the answering app\'s secret', () => {
      const files = withEdit(file, "  name: 'mcp-index-grant-client-secret'\n  properties", "  name: 'azure-client-secret'\n  properties");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/'grantClientSecretSecret' must be named exactly 'mcp-index-grant-client-secret'/)]);
    });

    it('fails with a second secrets list', () => {
      const files = withEdit(file, "activeRevisionsMode: 'Single'", "activeRevisionsMode: 'Single'\n      secrets: [\n        { name: 'other', value: 'x' }\n      ]");
      expect(checkTemplates(files)).toEqual(expect.arrayContaining([expect.stringMatching(/must declare one secrets list holding only mcp-index-grant-key, mcp-index-grant-client-secret/)]));
    });

    it('fails when the grant key is read with the Graph identity', () => {
      const files = withEdit(file, 'identity: syncStorageIdentity.id', 'identity: syncIdentity.id');
      expect(checkTemplates(files)).toEqual(
        expect.arrayContaining([expect.stringMatching(/secret 'mcp-index-grant-key' is not read with syncStorageIdentity/), expect.stringMatching(/the sync app uses identity 'syncIdentity\.id'/)]),
      );
    });

    it('fails when the grant key reference points at another secret', () => {
      const files = withEdit(file, 'keyVaultUrl: grantKeySecret.properties.secretUriWithVersion', "keyVaultUrl: 'https://vault.example.com/secrets/mcp-session-hmac-key'");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/'mcp-index-grant-key' does not reference grantKeySecret\.properties\.secretUriWithVersion/)]);
    });

    it('fails when the grant key secret is renamed', () => {
      const files = withEdit(file, "  name: 'mcp-index-grant-key'\n  properties", "  name: 'mcp-session-hmac-key'\n  properties");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/'grantKeySecret' must be named exactly 'mcp-index-grant-key'/)]);
    });

    it('fails when another setting names a secret', () => {
      const files = withEdit(file, "{ name: 'MCP_RUN_MODE',                value: 'sync' }", "{ name: 'MCP_RUN_MODE',                value: 'sync' }\n            { name: 'OTHER', secretRef: 'other' }");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/secretRefs are other, mcp-index-grant-key/)]);
    });

    it('fails when a role goes to the Graph identity', () => {
      const files = withEdit(file, /(resource grantKeyReaderRole[\s\S]*?principalId: )syncStorageIdentity/, '$1syncIdentity');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/role assignment 'grantKeyReaderRole' is not to syncStorageIdentity/)]);
    });

    it('fails when the storage identity is renamed to collide with the Graph identity', () => {
      const files = withEdit(file, "name: '${appName}-sync-storage'", "name: '${appName}-sync'");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/'syncStorageIdentity' is named '\$\{appName\}-sync', expected exactly '\$\{appName\}-sync-storage'/)]);
    });

    it('fails when given either session store key', () => {
      for (const key of ['MCP_DATA_ENCRYPTION_KEY', 'MCP_SESSION_HMAC_KEY']) {
        const files = withEdit(file, "{ name: 'MCP_RUN_MODE',                value: 'sync' }", `{ name: 'MCP_RUN_MODE',                value: 'sync' }\n            { name: '${key}', value: 'x' }`);
        expect(checkTemplates(files)).toEqual([expect.stringMatching(new RegExp(`names ${key}; it must hold no session store key`))]);
      }
    });

    it('fails without MCP_RUN_MODE=sync', () => {
      const files = withEdit(file, "{ name: 'MCP_RUN_MODE',                value: 'sync' }", "{ name: 'MCP_RUN_MODE',                value: 'answer' }");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/does not set MCP_RUN_MODE to 'sync'/)]);
    });

    it("fails with the host's landing page on", () => {
      const files = withEdit(file, /\n\s*\{ name: 'AzureWebJobsDisableHomepage', value: 'true' \}/, '');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/landing page/)]);
    });

    it('fails when it does not carry its own identity', () => {
      const files = withEdit(file, /\n\s*'\$\{syncIdentity\.id\}': \{\}/, '');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/the sync app does not carry identity '\$\{syncIdentity\.id\}'/)]);
    });

    it('fails when its identity is named like an answering one, or conditionally', () => {
      expect(checkTemplates(withEdit(file, "name: '${appName}-sync'", "name: '${appName}-runtime'"))).toEqual([
        expect.stringMatching(/'syncIdentity' is named '\$\{appName\}-runtime', expected exactly '\$\{appName\}-sync'/),
      ]);
      expect(checkTemplates(withEdit(file, "name: '${appName}-sync'", "name: useRuntime ? '${appName}-runtime' : '${appName}-sync'"))).toEqual([
        expect.stringMatching(/'syncIdentity' is named useRuntime \?/),
      ]);
    });

    it('fails when it pulls its image with another identity', () => {
      const files = withEdit(file, 'identity: acrPullIdentityId', 'identity: syncIdentity.id');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/the sync app uses identity 'syncIdentity\.id'/)]);
    });

    it('fails when it carries another identity, or a system-assigned one', () => {
      expect(checkTemplates(withEdit(file, "'${syncIdentity.id}': {}", "'${syncIdentity.id}': {}\n      '${runtimeIdentityId}': {}"))).toEqual([
        expect.stringMatching(/the sync app carries identity '\$\{runtimeIdentityId\}'/),
      ]);
      expect(checkTemplates(withEdit(file, "type: 'UserAssigned'", "type: 'SystemAssigned, UserAssigned'"))).toEqual([
        expect.stringMatching(/identity type is 'SystemAssigned, UserAssigned'/),
      ]);
    });

    it('is required', () => {
      const files = { ...real };
      delete files[file];
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/^sync-copy\.bicep: missing/)]);
    });
  });

  it('proves the identity names apart for any appName', () => {
    expect(distinct("'${appName}-runtime'", "'${appName}-sync'")).toBe(true);
    expect(distinct("'${appName}-acr-pull'", "'${appName}-sync'")).toBe(true);
    expect(distinct("'${appName}-acr-pull'", "'${appName}-runtime'")).toBe(true);
    // A suffix that ends another can collide: appName 'a-x' gives 'a-x-sync'.
    expect(distinct("'${appName}-x-sync'", "'${appName}-sync'")).toBe(false);
    expect(distinct("'${appName}-sync'", "'${appName}-sync'")).toBe(false);
    // Anything but a literal suffix proves nothing.
    expect(distinct("syncCopy ? '${appName}-sync' : '${appName}-runtime'", "'${appName}-sync'")).toBe(false);
    expect(distinct("'${appName}'", "'${appName}-sync'")).toBe(false);
  });

  describe('on what the templates evaluate to', () => {
    const realSnapshots = readSnapshots(join(root, 'infra', 'snapshots'));
    const SYNC_ID = /\/userAssignedIdentities\/m365-mcp-sync$/i;
    const copy = (): Record<string, Snapshot> => JSON.parse(JSON.stringify(realSnapshots)) as Record<string, Snapshot>;
    const isApp = (r: Resource, name: string): boolean => /^microsoft\.app\/containerapps$/i.test(r.type) && r.name === name;
    const syncIdOf = (snap: Snapshot): string =>
      Object.keys(snap.predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!.identity.userAssignedIdentities).find((k) => SYNC_ID.test(k))!;

    it('passes on the snapshots in infra/snapshots/', () => {
      expect(checkSnapshots(realSnapshots)).toEqual([]);
    });

    it('has a default and a sync-copy snapshot for both entry templates', () => {
      expect(Object.keys(realSnapshots)).toEqual(
        expect.arrayContaining(['main.default', 'main.sync-copy', 'container-app.default', 'container-app.sync-copy']),
      );
    });

    describe.each(['main', 'container-app'])('fails when %s', (template) => {
      const name = `${template}.sync-copy`;

      it('attaches the sync identity to the answering app, however it was spelled in source', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp'))!;
        // As Bicep evaluates the lowercase-type repro: the resolved id, lower case.
        app.identity.userAssignedIdentities[syncIdOf(snaps[name]).toLowerCase()] = {};
        const problems = checkSnapshots(snaps);
        expect(problems).toEqual(
          expect.arrayContaining([
            expect.stringMatching(new RegExp(`^snapshots/${name}\\.snapshot\\.json: changes 'microsoft\\.app/containerapps `)),
            expect.stringMatching(/Microsoft\.App\/containerApps 'm365-mcp' refers to the sync identity/),
          ]),
        );
      });

      it('grants the sync identity a role', () => {
        const snaps = copy();
        const id = syncIdOf(snaps[name]);
        snaps[name].predictedResources.push({
          type: 'Microsoft.Authorization/roleAssignments',
          name: 'granted',
          id: `${id}/providers/Microsoft.Authorization/roleAssignments/granted`,
          properties: { principalId: `[reference('${id}', '2023-01-31').principalId]` },
        });
        const problems = checkSnapshots(snaps);
        expect(problems.some((p) => p.includes("adds 'microsoft.authorization/roleassignments"))).toBe(true);
        expect(problems.some((p) => p.includes("roleAssignments 'granted' refers to the sync identity"))).toBe(true);
      });

      it('changes any resource the default deploys', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp'))!;
        app.identity.type = 'SystemAssigned';
        expect(checkSnapshots(snaps)).toEqual([expect.stringMatching(/changes 'microsoft\.app\/containerapps .*\/m365-mcp'/)]);
      });

      it('deploys a Graph resource, an app role assignment or a nested deployment', () => {
        for (const type of ['Microsoft.Graph/appRoleAssignedTo', 'microsoft.graph/applications', 'Microsoft.Resources/deployments', 'Microsoft.Resources/deploymentScripts']) {
          const snaps = copy();
          snaps[name].predictedResources.push({ type, name: 'extra', id: `/x/${type}/extra` });
          const problems = checkSnapshots(snaps);
          expect(problems.some((p) => p.startsWith(`snapshots/${name}.snapshot.json: deploys a`))).toBe(true);
          expect(problems.some((p) => p.includes('adds'))).toBe(true);
        }
      });

      it('drops the sync identity from the sync app', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!;
        delete app.identity.userAssignedIdentities[syncIdOf(snaps[name])];
        expect(checkSnapshots(snaps)).toEqual(
          expect.arrayContaining([expect.stringMatching(/must carry exactly two identities of its own besides its image-pull identity, carries 1/)]),
        );
      });

      it('gives the sync app a session store key', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!;
        app.properties.template.containers[0].env.push({ name: 'mcp_data_encryption_key', value: 'x' });
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/names mcp_data_encryption_key; it must hold no session store key/)]));
      });

      it('gives the sync app an ingress or secrets', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!;
        app.properties.configuration.Ingress = { external: false, targetPort: 80 };
        app.properties.configuration.secrets[0] = { ...app.properties.configuration.secrets[0], name: 's', value: 'x' };
        const problems = checkSnapshots(snaps);
        expect(problems).toEqual(expect.arrayContaining([expect.stringMatching(/has an ingress/), expect.stringMatching(/the sync app's secret is 's'/), expect.stringMatching(/carries a secret value/)]));
      });

      it('gives the sync app a second secret', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!;
        app.properties.configuration.secrets.push({ name: 'mcp-session-hmac-key', value: 'x' });
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/carries 3 secrets; it may carry only mcp-index-grant-key, mcp-index-grant-client-secret/)]));
      });

      it('reads the grant client secret with the Graph identity', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!;
        app.properties.configuration.secrets[1].identity = syncIdOf(snaps[name]);
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/secret 'mcp-index-grant-client-secret' is read with '.*-sync', not the one identity/)]));
      });

      it('binds the grant client secret to another setting', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!;
        app.properties.template.containers[0].env.find((e: { name: string }) => e.name === 'MCP_INDEX_GRANT_CLIENT_SECRET').name = 'AZURE_CLIENT_SECRET';
        expect(checkSnapshots(snaps)).toEqual([expect.stringMatching(/binds AZURE_CLIENT_SECRET to secret 'mcp-index-grant-client-secret'/)]);
      });

      it('does not deploy the grant client secret to the vault', () => {
        const snaps = copy();
        snaps[name].predictedResources = snaps[name].predictedResources.filter((r) => !(/vaults\/secrets$/i.test(r.type) && /mcp-index-grant-client-secret$/.test(r.id)));
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/must deploy exactly one Key Vault secret 'mcp-index-grant-client-secret', found 0/)]));
      });

      it('drops the storage identity\'s role on the grant client secret', () => {
        const snaps = copy();
        snaps[name].predictedResources = snaps[name].predictedResources.filter((r) => !(/roleAssignments$/i.test(r.type) && /secrets\/mcp-index-grant-client-secret\/providers\//.test(r.id)));
        expect(checkSnapshots(snaps)).toEqual([expect.stringMatching(/holds 0 roles on '.*\/secrets\/mcp-index-grant-client-secret', expected exactly one/)]);
      });

      it('binds another setting to a secret', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!;
        app.properties.template.containers[0].env.push({ name: 'OTHER', secretRef: 'mcp-index-grant-key' });
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/binds OTHER to secret 'mcp-index-grant-key'/)]));
      });

      const storageIdOf = (snap: Snapshot): string =>
        Object.keys(snap.predictedResources.find((r) => isApp(r, 'm365-mcp-sync'))!.identity.userAssignedIdentities).find((k) => /-sync-storage$/i.test(k))!;
      const roleOn = (snap: Snapshot, table: string): Resource =>
        snap.predictedResources.find((r) => /roleAssignments$/i.test(r.type) && new RegExp(`/tables/${table}/providers/`, 'i').test(r.id))!;
      const tableId = (snap: Snapshot, table: string): string =>
        snap.predictedResources.find((r) => /^microsoft\.storage\/storageaccounts\/tableservices\/tables$/i.test(r.type))!.id.replace(/\/tables\/[^/]+$/, `/tables/${table}`);
      const grantTo = (snap: Snapshot, scope: string, role: string, principal: string): void => {
        snap.predictedResources.push({
          type: 'Microsoft.Authorization/roleAssignments',
          id: `${scope}/providers/Microsoft.Authorization/roleAssignments/added`,
          name: 'added',
          properties: { principalId: `[reference('${principal}', '2023-01-31').principalId]`, roleDefinitionId: `/subscriptions/x/providers/Microsoft.Authorization/roleDefinitions/${role}` },
        });
      };

      it('gives the storage identity a role on the account', () => {
        const snaps = copy();
        const account = snaps[name].predictedResources.find((r) => /^microsoft\.storage\/storageaccounts\/tableservices\/tables$/i.test(r.type))!.id.replace(/\/tableServices\/.*$/, '');
        grantTo(snaps[name], account, '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3', storageIdOf(snaps[name]));
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/storage identity holds a role on '.*storageaccounts\/[a-z0-9]+'; it may hold roles only on single sync tables/)]));
      });

      it.each(['mcpSessions', 'mcpMsalCache', 'mcpInstallNonces'])('gives the storage identity a role on %s', (table) => {
        const snaps = copy();
        grantTo(snaps[name], tableId(snaps[name], table), '76199698-9eea-4c19-bc75-cec21354c6b6', storageIdOf(snaps[name]));
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(new RegExp(`holds a role on ${table.toLowerCase()}; it must hold none on the session`))]));
      });

      it('gives the storage identity write on a table it only reads', () => {
        const snaps = copy();
        roleOn(snaps[name], 'GlobalDenyList').properties.roleDefinitionId = '/subscriptions/x/providers/Microsoft.Authorization/roleDefinitions/0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3';
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/holds role 0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3 on '.*\/tables\/globaldenylist', expected 76199698/)]));
      });

      it('drops a role the copy needs', () => {
        const snaps = copy();
        const role = roleOn(snaps[name], 'IndexGrantStops');
        snaps[name].predictedResources = snaps[name].predictedResources.filter((r) => r !== role);
        expect(checkSnapshots(snaps)).toEqual([expect.stringMatching(/holds 0 roles on '.*\/tables\/indexgrantstops', expected exactly one/)]);
      });

      it('gives the storage identity a role on the whole vault', () => {
        const snaps = copy();
        const vault = snaps[name].predictedResources.find((r) => /vaults\/secrets$/i.test(r.type) && /mcp-index-grant-key$/.test(r.id))!.id.replace(/\/secrets\/.*$/, '');
        grantTo(snaps[name], vault, '4633458b-17de-408a-b874-0445c86b69e6', storageIdOf(snaps[name]));
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/storage identity holds a role on '.*\/vaults\/[^/']+'; it may hold roles only/)]));
      });

      it('gives the Graph identity an Azure role', () => {
        const snaps = copy();
        grantTo(snaps[name], tableId(snaps[name], 'IndexGrants'), '76199698-9eea-4c19-bc75-cec21354c6b6', syncIdOf(snaps[name]));
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/the Graph identity holds Azure role/)]));
      });

      it('lets another resource refer to the storage identity', () => {
        const snaps = copy();
        const app = snaps[name].predictedResources.find((r) => isApp(r, 'm365-mcp'))!;
        app.properties.template.containers[0].env.push({ name: 'X', value: `[reference('${storageIdOf(snaps[name])}', '2023-01-31').clientId]` });
        expect(checkSnapshots(snaps)).toEqual(expect.arrayContaining([expect.stringMatching(/Microsoft\.App\/containerApps 'm365-mcp' refers to the storage identity/)]));
      });

      it('does not create a sync table', () => {
        const snaps = copy();
        const id = tableId(snaps[name], 'IndexGrantUsage');
        snaps[name].predictedResources = snaps[name].predictedResources.filter((r) => r.id !== id);
        expect(checkSnapshots(snaps)).toEqual([expect.stringMatching(/does not create table '.*\/tables\/indexgrantusage'/)]);
      });

      it('has no sync app, or the snapshot is missing', () => {
        const snaps = copy();
        snaps[name].predictedResources = snaps[name].predictedResources.filter((r) => !isApp(r, 'm365-mcp-sync'));
        expect(checkSnapshots(snaps)).toEqual([expect.stringMatching(/must deploy exactly one Container App with MCP_RUN_MODE=sync, found 0/)]);
        const missing = copy();
        delete missing[name];
        expect(checkSnapshots(missing)).toEqual([expect.stringMatching(new RegExp(`^snapshots/${name}\\.snapshot\\.json: missing`))]);
      });

      it('deploys a sync app with syncCopy off', () => {
        const snaps = copy();
        snaps[`${template}.default`] = snaps[name];
        expect(checkSnapshots(snaps).some((p) => p.includes(`${template}.default.snapshot.json: deploys a sync app`))).toBe(true);
      });
    });
  });

  describe('the table list', () => {
    const list = JSON.parse(readFileSync(join(root, 'infra', 'sync-tables.json'), 'utf8')) as { read: string[]; readWrite: string[] };

    it('passes on infra/sync-tables.json', () => {
      expect(checkTableList(list)).toEqual([]);
    });

    it('fails when the template list gains a table', () => {
      expect(checkTableList({ ...list, readWrite: [...list.readWrite, 'mcpSessions'] })).toEqual([expect.stringMatching(/'readWrite' is \[.*mcpSessions\]/)]);
    });

    it('fails when a read table moves to read-write', () => {
      const problems = checkTableList({ read: list.read.filter((t) => t !== 'serviceSettings'), readWrite: [...list.readWrite, 'serviceSettings'] });
      expect(problems).toHaveLength(2);
    });
  });

  it('runs in CI', () => {
    const ci = readFileSync(join(root, '.github', 'workflows', 'ci.yml'), 'utf8');
    expect(ci).toMatch(/run: node scripts\/sync-identity-check\.js/);
  });
});
