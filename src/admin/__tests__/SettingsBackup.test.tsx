import React from 'react';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it } from 'vitest';
import SettingsBackup from '../components/SettingsBackup';
import { stubFetch } from './fetchStub';

const SNAP = { name: 'snapshots/2026-03-02T09-00-00.000Z_000001_change_0a1b2c3d.json', takenAt: '2026-03-02T09:00:00.000Z', reason: 'change' };

function status(over: Record<string, unknown> = {}) {
  return { configured: true, retentionDays: 90, lastSnapshot: { ...SNAP, ageSeconds: 300 }, lastChange: null, changeWithoutSnapshot: false, snapshots: [SNAP], ...over };
}

const PLAN = {
  snapshot: SNAP,
  currentDigest: 'sha256:now',
  loosening: 1,
  changes: [
    { table: 'GlobalDenyList', partitionKey: 't:mail', rowKey: 'RmluYW5jZQ', kind: 'add', loosens: false, summary: 'Adds global mail deny entry "Finance"' },
    { table: 'EmailOutputModePolicy', partitionKey: 't', rowKey: '__tenant__', kind: 'change', loosens: true, summary: 'Enforced draft mode (tenant): off' },
  ],
};

describe('SettingsBackup', () => {
  it('shows the age of the last snapshot', async () => {
    stubFetch(({ url }) => (url === '/api/manage/settings-backup' ? { body: status() } : undefined));
    render(<SettingsBackup />);
    expect(await screen.findByText(/Last snapshot 5 minutes ago/)).toBeInTheDocument();
    expect(screen.getByText('OK')).toBeInTheDocument();
  });

  it('calls out a change that has no snapshot', async () => {
    stubFetch(({ url }) => (url === '/api/manage/settings-backup'
      ? { body: status({ changeWithoutSnapshot: true, lastChange: { changedAt: '2026-03-02T10:00:00.000Z', operation: 'GlobalDenyList' } }) }
      : undefined));
    render(<SettingsBackup />);
    expect(await screen.findByText(/has no snapshot/)).toBeInTheDocument();
    expect(screen.getByText('Attention')).toBeInTheDocument();
  });

  it('says when backup is not configured and offers no restore', async () => {
    stubFetch(({ url }) => (url === '/api/manage/settings-backup' ? { body: { configured: false, snapshots: [] } } : undefined));
    render(<SettingsBackup />);
    expect(await screen.findByText(/not configured/)).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: 'Preview' })).toBeNull();
  });

  it('previews, marks loosening changes, and restores only once they are acknowledged', async () => {
    const user = userEvent.setup();
    const calls = stubFetch(({ url, method }) => {
      if (url === '/api/manage/settings-backup' && method === 'GET') return { body: status() };
      if (url === '/api/manage/settings-backup/preview') return { body: PLAN };
      if (url === '/api/manage/settings-backup/restore') return { body: { applied: 2, preRestoreSnapshot: 'snapshots/pre.json' } };
      return undefined;
    });
    render(<SettingsBackup />);
    await user.type(await screen.findByLabelText('Restore to'), '2026-03-02T09:30');
    await user.click(screen.getByRole('button', { name: 'Preview' }));

    expect(await screen.findByText(/2 change\(s\); 1 loosen access/)).toBeInTheDocument();
    expect(screen.getByText('Loosens access:')).toBeInTheDocument();
    const restore = screen.getByRole('button', { name: 'Restore these settings' });
    expect(restore).toBeDisabled();

    await user.click(screen.getByRole('checkbox'));
    await user.click(restore);
    await waitFor(() => expect(screen.getByText(/Restored 2 change\(s\)/)).toBeInTheDocument());

    const preview = calls.find((c) => c.url.endsWith('/preview'));
    expect(preview?.body).toEqual({ at: new Date('2026-03-02T09:30').toISOString() });
    expect(calls.find((c) => c.url.endsWith('/restore'))?.body).toEqual({ snapshot: SNAP.name, currentDigest: 'sha256:now', acknowledgeLoosening: true });
  });
});
