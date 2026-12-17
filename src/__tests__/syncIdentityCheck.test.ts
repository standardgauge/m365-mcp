/**
 * The template check that keeps the sync copy's identity off the answering app.
 *
 * scripts/sync-identity-check.js runs in CI against infra/. These tests run the
 * same function against the real templates, which must pass, and against
 * copies broken in each way the check exists to catch, which must fail with a
 * message naming the problem. A check that passes everything would pass the
 * first half on its own; the second half is what shows it can fail.
 */
import { readFileSync } from 'fs';
import { join } from 'path';

interface Check {
  checkTemplates: (files: Record<string, string>) => string[];
  readInfra: (dir: string) => Record<string, string>;
}

const { checkTemplates, readInfra } = require('../../scripts/sync-identity-check.js') as Check;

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
          expect.stringMatching(new RegExp(`^${file}: .*declares or references the sync identity`)),
        ]),
      );
    });

    it('attaches the sync identity through an existing reference under another name', () => {
      const files = withEdit(file, ANSWERING_IDENTITIES, `$1\n      '\${borrowed.id}': {}`);
      files[file] += SYNC_IDENTITY_EXISTING;
      const problems = checkTemplates(files);
      expect(problems.some((p) => p.includes("declares or references the sync identity ('borrowed')"))).toBe(true);
      expect(problems.some((p) => p.includes("carries identity '${borrowed.id}'"))).toBe(true);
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

    it('deploys the sync copy without the option, or with it on by default', () => {
      expect(checkTemplates(withEdit(file, "module syncCopyApp 'sync-copy.bicep' = if (syncCopy) {", "module syncCopyApp 'sync-copy.bicep' = {"))).toEqual([
        expect.stringMatching(/deployed without 'if \(syncCopy\)'/),
      ]);
      expect(checkTemplates(withEdit(file, 'param syncCopy bool = false', 'param syncCopy bool = true'))).toEqual([
        expect.stringMatching(/'param syncCopy bool = false' is missing/),
      ]);
    });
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

    it('fails with a secret', () => {
      const files = withEdit(file, "activeRevisionsMode: 'Single'", "activeRevisionsMode: 'Single'\n      secrets: [\n        { name: 'azure-client-secret', value: 'x' }\n      ]");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/carries secrets/)]);
    });

    it('fails without MCP_RUN_MODE=sync', () => {
      const files = withEdit(file, "{ name: 'MCP_RUN_MODE',                value: 'sync' }", "{ name: 'MCP_RUN_MODE',                value: 'answer' }");
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/does not set MCP_RUN_MODE to 'sync'/)]);
    });

    it("fails with the host's landing page on", () => {
      const files = withEdit(file, /\n\s*\{ name: 'AzureWebJobsDisableHomepage', value: 'true' \}/, '');
      expect(checkTemplates(files)).toEqual([expect.stringMatching(/landing page/)]);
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

  it('runs in CI', () => {
    const ci = readFileSync(join(root, '.github', 'workflows', 'ci.yml'), 'utf8');
    expect(ci).toMatch(/run: node scripts\/sync-identity-check\.js/);
  });
});
