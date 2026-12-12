jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));

import * as React from 'react';
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { Board } from '../src/webparts/helpDesk/board';
import { HelpDesk } from '../src/webparts/helpDesk/HelpDesk';
import { MemoryStore } from './memoryStore';

const column = (name: string): ReturnType<typeof within> => within(screen.getByRole('region', { name }));

describe('HelpDesk', () => {
  it('sets up the demo and lets people move cards', async () => {
    render(<HelpDesk board={new Board(new MemoryStore(), 'Sam Rivera')} />);
    fireEvent.click(await screen.findByText('Set up demo'));
    fireEvent.click(await screen.findByLabelText('Start: Order more whiteboard pens'));
    await waitFor(() => expect(column('In progress').getByText('Order more whiteboard pens')).toBeTruthy());
  });

  it('points out what a tool found until the user shows all', async () => {
    const board = new Board(new MemoryStore(), 'Sam Rivera');
    await board.setUp();
    const { container } = render(<HelpDesk board={board} />);
    await screen.findByText('New (4)');
    await act(async () => {
      await board.find({ text: 'sink' });
    });
    expect(screen.getByRole('status').textContent).toContain('1 request matches');
    expect(container.querySelectorAll('[aria-current]')).toHaveLength(1);
    fireEvent.click(screen.getByText('Show all'));
    expect(container.querySelectorAll('[aria-current]')).toHaveLength(0);
  });

  it('asks before a reset', async () => {
    const store = new MemoryStore();
    const board = new Board(store, 'Sam Rivera');
    await board.setUp();
    const reset = jest.spyOn(store, 'reset');
    render(<HelpDesk board={board} />);
    const button = await screen.findByText('Reset demo');
    await waitFor(() => expect(button.closest('button')!.disabled).toBe(false));
    fireEvent.click(button);
    fireEvent.click(await screen.findByText('Cancel'));
    expect(reset).not.toHaveBeenCalled();
    fireEvent.click(button);
    fireEvent.click(await screen.findByText('Reset'));
    await waitFor(() => expect(reset).toHaveBeenCalledTimes(1));
  });

  it('offers to try again after a failure', async () => {
    const store = new MemoryStore([]);
    const load = jest.spyOn(store, 'load').mockRejectedValueOnce(new Error('SharePoint is busy.'));
    render(<HelpDesk board={new Board(store, 'Sam Rivera')} />);
    expect(await screen.findByText('SharePoint is busy.')).toBeTruthy();
    fireEvent.click(screen.getByText('Try again'));
    expect(await screen.findByText('New (0)')).toBeTruthy();
    expect(load).toHaveBeenCalledTimes(2);
  });
});
