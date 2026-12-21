import React from 'react';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { act } from 'react';
import { describe, expect, it, vi } from 'vitest';
import { CLEAR_POLL_MS, IndexAdmin, IndexMyMailbox } from '../components/IndexConsole';
import { stubFetch } from './fetchStub';

const MENU = { lifetimes: ['14d', '30d', '90d', '180d', '365d', 'always'], defaultLifetime: '90d' };

const ADMIN_VIEW = {
  menu: MENU,
  siteNotice: 'Everything in the site will be indexed, including folders most people there cannot open.',
  indexAvailable: true,
  mailboxes: [],
  sites: [],
  pickable: [{ id: 'site-1', name: 'Deals' }],
  signals: [],
  clears: [],
  suspended: { suspended: false, by: null, at: null },
};

describe('IndexConsole', () => {
  it('shows nothing, to a person or an administrator, while the feature is off', async () => {
    const calls = stubFetch(({ url }) => (url.startsWith('/api/manage/index/') ? { status: 404, body: { error: 'Not found' } } : undefined));
    const { container } = render(<><IndexMyMailbox userId="u" /><IndexAdmin userId="a" /></>);
    await waitFor(() => expect(calls).toHaveLength(2));
    expect(container).toBeEmptyDOMElement();
  });

  it('shows a clear the index hasn\'t recorded as not cleared yet', async () => {
    stubFetch(({ url }) => (url === '/api/manage/index/me'
      ? {
          body: {
            menu: MENU, notice: 'n', grant: null, indexAvailable: true, mailbox: null, readsToday: 0, suspended: false,
            clears: [{ requestId: 'clr_1', kind: 'stop', target: { kind: 'mailbox', owner: 'o' }, requestedAt: '2026-12-01T00:00:00Z', state: 'not_cleared_yet', tries: 3, lastCode: 'unavailable', countBefore: null, countAfter: null, backupExpiresAt: null }],
          },
        }
      : undefined));
    render(<IndexMyMailbox userId="u" />);
    expect(await screen.findByText('Not cleared yet')).toBeInTheDocument();
    expect(screen.getByText(/3 tries so far/)).toBeInTheDocument();
  });

  it('reads the page again while a clear is under way, until it shows as cleared with its counts, then stops', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    try {
      const clear = { requestId: 'clr_1', kind: 'rebuild', target: { kind: 'firm' }, requestedAt: '2026-12-01T00:00:00Z', tries: 1, lastCode: null, countBefore: 12, backupExpiresAt: '2026-12-11T00:00:00Z' };
      let reads = 0;
      const calls = stubFetch(({ url, method }) => {
        if (url !== '/api/manage/index/admin' || method !== 'GET') return undefined;
        reads++;
        const done = reads >= 2;
        return { body: { ...ADMIN_VIEW, clears: [{ ...clear, state: done ? 'done' : 'under_way', countAfter: done ? 0 : null }] } };
      });
      render(<IndexAdmin userId="a" />);
      expect(await screen.findByText('Under way')).toBeInTheDocument();
      await act(async () => { await vi.advanceTimersByTimeAsync(CLEAR_POLL_MS); });
      expect(await screen.findByText('Cleared')).toBeInTheDocument();
      expect(screen.getByText(/After: 0\./)).toBeInTheDocument();
      const after = calls.length;
      await act(async () => { await vi.advanceTimersByTimeAsync(3 * CLEAR_POLL_MS); });
      expect(calls.length).toBe(after);
    } finally {
      vi.useRealTimers();
    }
  });

  it('adds a site only once the administrator has acknowledged that everything in it is indexed', async () => {
    const calls = stubFetch(({ method, url }) => {
      if (url === '/api/manage/index/admin' && method === 'GET') return { body: ADMIN_VIEW };
      if (url === '/api/manage/index/admin/site-screen') return { body: { screenId: 's'.repeat(32), menu: MENU, notice: ADMIN_VIEW.siteNotice } };
      if (url === '/api/manage/index/admin/sites') return { body: { outcome: 'accepted', record: 4 } };
      return undefined;
    });
    render(<IndexAdmin userId="a" />);
    await userEvent.click(await screen.findByRole('button', { name: 'Deals' }));
    const add = await screen.findByRole('button', { name: 'Add to the index' });
    expect(add).toBeDisabled();
    expect(screen.getByRole('combobox', { name: 'How long' })).toHaveValue('90d');
    await userEvent.click(screen.getByRole('checkbox'));
    await userEvent.click(add);
    await waitFor(() => expect(calls.some((c) => c.url === '/api/manage/index/admin/sites')).toBe(true));
    expect(calls.find((c) => c.url === '/api/manage/index/admin/sites')?.body).toEqual({ screenId: 's'.repeat(32), lifetime: '90d', acknowledged: true });
  });
});
