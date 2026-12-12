import { act, fireEvent, screen, waitFor } from '@testing-library/react';
import type { ConfirmationRequest } from '../src';
import { createFluentConfirmationProvider } from '../src/fluent';

const request = (overrides: Partial<ConfirmationRequest> = {}): ConfirmationRequest => ({
  toolName: 'test.write',
  toolTitle: 'Write',
  summary: 'Change the title',
  details: [{ label: 'Title', value: '<img src=x onerror=alert(1)>' }],
  signal: new AbortController().signal,
  ...overrides
});

describe('Fluent confirmation dialog', () => {
  it('shows what will change as plain text and resolves true on Allow', async () => {
    const answer = createFluentConfirmationProvider({ guardClicks: false }).confirm(request());
    expect(await screen.findByText('Change the title')).toBeTruthy();
    expect(screen.getByText('<img src=x onerror=alert(1)>')).toBeTruthy();
    expect(document.querySelector('img')).toBeNull();

    fireEvent.click(screen.getByText('Allow'));
    expect(await answer).toBe(true);
    await waitFor(() => expect(screen.queryByText('Change the title')).toBeNull());
  });

  it('resolves false on Cancel', async () => {
    const answer = createFluentConfirmationProvider().confirm(request());
    fireEvent.click(await screen.findByText('Cancel'));
    expect(await answer).toBe(false);
  });

  it('ignores scripted clicks on Allow', async () => {
    const answer = createFluentConfirmationProvider().confirm(request());
    (await screen.findByText('Allow')).click();
    expect(screen.getByText('Change the title')).toBeTruthy();
    fireEvent.click(screen.getByText('Cancel'));
    expect(await answer).toBe(false);
  });

  it('closes when the request is aborted', async () => {
    const controller = new AbortController();
    const answer = createFluentConfirmationProvider().confirm(request({ signal: controller.signal }));
    await screen.findByText('Change the title');
    act(() => controller.abort());
    expect(await answer).toBe(false);
    expect(screen.queryByText('Change the title')).toBeNull();
  });

  it('shows one request at a time', async () => {
    const provider = createFluentConfirmationProvider();
    const first = provider.confirm(request({ summary: 'First' }));
    const second = provider.confirm(request({ summary: 'Second' }));
    await screen.findByText('First');
    expect(screen.queryByText('Second')).toBeNull();

    fireEvent.click(screen.getByText('Cancel'));
    expect(await first).toBe(false);
    await screen.findByText('Second');
    fireEvent.click(screen.getByText('Cancel'));
    expect(await second).toBe(false);
  });
});
