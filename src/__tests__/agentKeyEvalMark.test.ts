/**
 * The evaluation mark on an agent key row (services/agentKeys.ts,
 * docs/eval-search.md), over in-memory Table Storage: it is written to its
 * own columns, an owner's later edit of label or policy leaves it alone, it
 * clears, and the public view says whether a key carries it.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';

import { memoryTables } from './fixtures/memoryTables';
import {
  createAgentKey, generateAgentKeyId, generateAgentKeyToken, loadAgentKeyByToken, publicAgentKey, setAgentKeyEvalParticipant, updateAgentKey,
} from '../services/agentKeys.js';

beforeEach(() => memoryTables.clear());

it('marks a key, survives an owner\'s edit, and clears', async () => {
  const token = generateAgentKeyToken();
  const policy = { services: ['mail', 'sharepoint'], readOnlyServices: [], allowedSites: [] };
  await createAgentKey(token, generateAgentKeyId(), {
    tenantId: 't', userId: 'u', userEmail: 'u@fabrikam.com', label: 'eval', sessionStorageKey: 's', policy, expiresAt: Date.now() + 86_400_000,
  });
  const fresh = (await loadAgentKeyByToken(token))!;
  expect(fresh.evalParticipantAt).toBe(0);
  expect(publicAgentKey(fresh).evalParticipant).toBe(false);

  await setAgentKeyEvalParticipant(fresh, true, 'admin-1', 1_000);
  const marked = (await loadAgentKeyByToken(token))!;
  expect(marked).toMatchObject({ evalParticipantAt: 1_000, evalParticipantBy: 'admin-1', label: 'eval', policy });
  expect(publicAgentKey(marked).evalParticipant).toBe(true);

  await updateAgentKey(marked, { label: 'renamed', policy: { ...policy, services: ['mail'] } }, 'u');
  expect((await loadAgentKeyByToken(token))!.evalParticipantAt).toBe(1_000);

  await setAgentKeyEvalParticipant((await loadAgentKeyByToken(token))!, false, 'admin-1');
  expect((await loadAgentKeyByToken(token))!).toMatchObject({ evalParticipantAt: 0, label: 'renamed' });
});
