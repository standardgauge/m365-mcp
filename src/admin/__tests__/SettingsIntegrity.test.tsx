import React from 'react';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it } from 'vitest';
import SettingsIntegrity from '../components/SettingsIntegrity';
import { stubFetch } from './fetchStub';

const MISSING = {
  status: 'missing',
  missing: [{ id: 'globalDenyList', table: 'GlobalDenyList', label: 'Global deny list' }],
};

describe('SettingsIntegrity', () => {
  it('shows nothing while the settings are intact', async () => {
    const calls = stubFetch(({ url }) => (url === '/api/manage/settings-integrity' ? { body: { status: 'ok', missing: [] } } : undefined));
    const { container } = render(<SettingsIntegrity userId="admin" />);
    await waitFor(() => expect(calls).toHaveLength(1));
    expect(container).toBeEmptyDOMElement();
  });

  it('names what is missing and confirms it', async () => {
    let state: unknown = MISSING;
    const calls = stubFetch(({ method, url, body }) => {
      if (url !== '/api/manage/settings-integrity') return undefined;
      if (method === 'POST') {
        expect(body).toEqual({ confirm: true });
        state = { status: 'ok', missing: [] };
        return { body: { status: 'ok', missing: MISSING.missing } };
      }
      return { body: state };
    });
    const { container } = render(<SettingsIntegrity userId="admin" />);

    expect(await screen.findByRole('alert')).toHaveTextContent('Global deny list');
    expect(screen.getByRole('alert')).toHaveTextContent('every Microsoft 365 call is refused');

    await userEvent.click(screen.getByRole('button', { name: 'Confirm settings' }));
    await waitFor(() => expect(container).toBeEmptyDOMElement());
    expect(calls.map((c) => c.method)).toEqual(['GET', 'POST', 'GET']);
  });

  it('says so when the state cannot be read', async () => {
    stubFetch(() => ({ status: 500, body: { error: 'Settings could not be read or written' } }));
    render(<SettingsIntegrity userId="admin" />);
    expect(await screen.findByText(/Settings integrity could not be read/)).toBeInTheDocument();
  });
});
