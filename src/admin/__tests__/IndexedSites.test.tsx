import React from 'react';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it } from 'vitest';
import IndexedSites from '../components/IndexedSites';
import { stubFetch } from './fetchStub';

const NOTICE = 'Everything in this site will be indexed, including folders and files most people in it cannot open.';
const ALLOWED = [{ id: 'fabrikam.sharepoint.com,1,2', name: 'Deals' }, { id: 'fabrikam.sharepoint.com,3,4', name: 'Board' }];

function state(sites: unknown[] = []) {
  return { enabled: true, notice: NOTICE, lifetimes: ['14d', '30d', '90d', '180d', '365d', 'always'], defaultLifetime: '90d', sites };
}

describe('IndexedSites', () => {
  it('shows nothing when chosen sites are off', async () => {
    const calls = stubFetch(({ url }) => (url === '/api/manage/indexed-sites' ? { status: 404 } : undefined));
    const { container } = render(<IndexedSites allowedSites={ALLOWED} />);
    await waitFor(() => expect(calls).toHaveLength(1));
    expect(container).toBeEmptyDOMElement();
  });

  it('shows what picking a site means, and sends the pick only once it is confirmed', async () => {
    const user = userEvent.setup();
    const calls = stubFetch(({ url, method }) => {
      if (url === '/api/manage/indexed-sites' && method === 'GET') return { body: state() };
      if (url === '/api/manage/indexed-sites' && method === 'POST') return { body: { ok: true } };
      return undefined;
    });
    render(<IndexedSites allowedSites={ALLOWED} />);
    await user.selectOptions(await screen.findByLabelText('Site to index'), 'Deals');

    expect(screen.getByRole('alert')).toHaveTextContent(NOTICE);
    const button = screen.getByRole('button', { name: 'Index this site' });
    expect(button).toBeDisabled();

    await user.click(screen.getByLabelText(/everything in this site will be indexed/i));
    expect(button).toBeEnabled();
    await user.click(button);

    await waitFor(() => expect(calls.some((c) => c.method === 'POST')).toBe(true));
    expect(calls.find((c) => c.method === 'POST')!.body).toEqual({ siteId: ALLOWED[0].id, lifetime: '90d', acknowledgeEverythingIndexed: true });
  });

  it('offers only allowed sites not already chosen, and removes one', async () => {
    const user = userEvent.setup();
    const chosen = { siteId: ALLOWED[0].id, name: 'Deals', lifetime: '90d', chosenAt: '2026-12-01T00:00:00Z', chosenBy: 'admin@fabrikam.com', expiresAt: '2027-03-01T00:00:00Z' };
    const calls = stubFetch(({ url, method }) => {
      if (url === '/api/manage/indexed-sites' && method === 'GET') return { body: state([chosen]) };
      if (url.startsWith('/api/manage/indexed-sites?siteId=') && method === 'DELETE') return { body: { ok: true, removed: true } };
      return undefined;
    });
    render(<IndexedSites allowedSites={ALLOWED} />);
    const select = await screen.findByLabelText('Site to index');
    expect([...select.querySelectorAll('option')].map((o) => o.textContent)).toEqual(['— select an allowed site to index —', 'Board']);
    await user.click(screen.getByRole('button', { name: 'Remove' }));
    await waitFor(() => expect(calls.some((c) => c.method === 'DELETE')).toBe(true));
    expect(calls.find((c) => c.method === 'DELETE')!.url).toBe(`/api/manage/indexed-sites?siteId=${encodeURIComponent(ALLOWED[0].id)}`);
  });
});
