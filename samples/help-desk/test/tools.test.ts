jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));

import { createToolRegistry, type ConfirmationRequest, type ToolRegistry } from 'spfx-webmcp';
import { Board } from '../src/webparts/helpDesk/board';
import { summarize } from '../src/webparts/helpDesk/requests';
import { createSampleRequests } from '../src/webparts/helpDesk/sampleRequests';
import { registerHelpDeskTools } from '../src/webparts/helpDesk/tools';
import { MemoryStore } from './memoryStore';

describe('help desk tools', () => {
  let registry: ToolRegistry;
  let store: MemoryStore;
  let board: Board;
  let confirm: jest.Mock<Promise<boolean>, [ConfirmationRequest]>;

  const idOf = (title: RegExp): number => store.requests!.find((request) => title.test(request.title))!.id;

  beforeEach(async () => {
    registry = createToolRegistry();
    store = new MemoryStore();
    board = new Board(store, 'Sam Rivera');
    await board.setUp();
    confirm = jest.fn().mockResolvedValue(true);
    registry.addConfirmationProvider({ confirm });
    registerHelpDeskTools(registry, board, 'sample', document.body);
  });

  it('finds urgent, unassigned requests and highlights them', async () => {
    const result = await registry.execute('helpdesk.requests.find', { priority: 'Urgent', assignee: 'nobody', openOnly: true });
    expect(result).toMatchObject({ ok: true, data: { total: 2 } });
    expect([...board.getState().highlighted].sort()).toEqual([idOf(/Badge/), idOf(/Water/)].sort());
    expect(board.getState().message).toBe('2 requests match');
    expect(confirm).not.toHaveBeenCalled();
  });

  it('needs every word to match, in any field', async () => {
    expect(await registry.execute('helpdesk.requests.find', { text: 'sink KITCHEN' })).toMatchObject({ data: { total: 1 } });
    expect(await registry.execute('helpdesk.requests.find', { text: 'sink projector' })).toMatchObject({ data: { total: 0 } });
  });

  it('adds a request after confirmation and puts it on the board', async () => {
    const result = await registry.execute('helpdesk.requests.create', { title: ' Projector broken ', location: 'Room 204' });
    expect(result).toMatchObject({ ok: true, data: { title: 'Projector broken', status: 'New', priority: 'Normal', assignee: '' } });
    expect(confirm.mock.calls[0][0].details).toEqual([
      { label: 'Problem', value: 'Projector broken' },
      { label: 'Location', value: 'Room 204' },
      { label: 'Priority', value: 'Normal' }
    ]);
    expect(board.getState().requests[0].title).toBe('Projector broken');
    expect(board.getState().highlighted).toEqual([board.getState().requests[0].id]);
  });

  it('changes nothing when the user declines', async () => {
    confirm.mockResolvedValue(false);
    const add = jest.spyOn(store, 'add');
    expect(await registry.execute('helpdesk.requests.create', { title: 'x' })).toMatchObject({ error: { code: 'USER_DECLINED' } });
    expect(add).not.toHaveBeenCalled();
  });

  it('shows what will change and resolves "me" before asking', async () => {
    const id = idOf(/Badge/);
    const result = await registry.execute('helpdesk.requests.update', { id, assignee: 'me', status: 'In progress', priority: 'Urgent' });
    expect(result).toMatchObject({ ok: true, data: { assignee: 'Sam Rivera', status: 'In progress' } });
    expect(confirm.mock.calls[0][0].details).toEqual([
      { label: 'Request', value: 'Badge reader rejects new starters' },
      { label: 'Status', value: 'New → In progress' },
      { label: 'Assigned to', value: 'Nobody → Sam Rivera' }
    ]);
  });

  it('does not ask about an update that changes nothing or a request that does not exist', async () => {
    const id = idOf(/Badge/);
    expect(await registry.execute('helpdesk.requests.update', { id, status: 'New' })).toMatchObject({ error: { code: 'INVALID_INPUT' } });
    expect(await registry.execute('helpdesk.requests.update', { id })).toMatchObject({ error: { code: 'INVALID_INPUT' } });
    expect(await registry.execute('helpdesk.requests.update', { id: 999, status: 'Done' })).toMatchObject({ error: { code: 'NOT_FOUND' } });
    expect(confirm).not.toHaveBeenCalled();
  });

  it('does not overwrite a change made while the dialog is open, and never shows agents the version', async () => {
    const id = idOf(/Badge/);
    confirm.mockImplementationOnce(async () => {
      await store.update(id, { assignee: 'Avery Chen' }, (await store.get(id)).version);
      return true;
    });
    expect(await registry.execute('helpdesk.requests.update', { id, assignee: 'me' })).toMatchObject({ error: { code: 'CONFLICT' } });
    expect((await store.get(id)).assignee).toBe('Avery Chen');

    const results = [
      await registry.execute('helpdesk.requests.find', {}),
      await registry.execute('helpdesk.requests.create', { title: 'x' }),
      await registry.execute('helpdesk.requests.update', { id, assignee: 'me' })
    ];
    expect(results.map(({ ok }) => ok)).toEqual([true, true, true]);
    expect(JSON.stringify(results)).not.toContain('version');
  });

  it('summarizes the last week', async () => {
    expect(await registry.execute('helpdesk.requests.summary')).toMatchObject({
      ok: true,
      data: {
        days: 7,
        reported: 6,
        resolved: 1,
        open: 6,
        openByPriority: { Low: 1, Normal: 2, Urgent: 3 },
        oldestOpen: { title: 'Standing desk stuck at full height' }
      }
    });
  });

  it('explains that the demo is not set up', async () => {
    store.requests = undefined;
    for (const [name, input] of [
      ['helpdesk.requests.find', {}],
      ['helpdesk.requests.summary', {}],
      ['helpdesk.requests.create', { title: 'x' }],
      ['helpdesk.requests.update', { id: 1, status: 'Done' }]
    ] as const) {
      expect(await registry.execute(name, input)).toMatchObject({
        error: { code: 'NOT_FOUND', message: expect.stringContaining('Set up demo') }
      });
    }
    expect(confirm).not.toHaveBeenCalled();
  });

  it('registers all tools or none', () => {
    const other = createToolRegistry();
    other.register(
      { name: 'helpdesk.requests.create', description: 'x', access: 'read', inputSchema: { type: 'object' }, execute: () => 1 },
      { owner: 'other' }
    );
    expect(() => registerHelpDeskTools(other, board, 'sample', document.body)).toThrow();
    expect(other.list().map(({ owner }) => owner)).toEqual(['other']);
  });
});

it('summarizes an empty board', () => {
  expect(summarize([], 7, new Date())).toEqual({
    days: 7,
    reported: 0,
    resolved: 0,
    open: 0,
    openByPriority: { Low: 0, Normal: 0, Urgent: 0 },
    urgentUnassigned: []
  });
  expect(createSampleRequests(new Date())).toHaveLength(8);
});
