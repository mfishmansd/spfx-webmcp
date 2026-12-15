jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));

import type { SPHttpClient } from '@microsoft/sp-http';
import { SharePointRequestStore } from '../src/webparts/helpDesk/requestList';
import { createSampleRequests } from '../src/webparts/helpDesk/sampleRequests';

const OWN_DESCRIPTION = 'Made-up requests for the spfx-webmcp help desk demo. Safe to delete.';
const ITEM = { '@odata.etag': '"5"', Id: 3, Title: 'Leak', HdDetails: null, HdLocation: 'Kitchen', HdPriority: 'Urgent', HdStatus: 'New', HdAssignee: null, HdReported: '2026-01-01T00:00:00Z', HdResolved: null };

interface Reply {
  readonly status?: number;
  readonly body?: unknown;
}

describe('SharePointRequestStore', () => {
  const samples = createSampleRequests(new Date());
  let get: jest.Mock;
  let post: jest.Mock;
  let store: SharePointRequestStore;

  const reply = ({ status = 200, body = {} }: Reply): object => ({ ok: status < 300, status, json: async () => body });
  const posted = (part: string): unknown[] =>
    post.mock.calls.filter(([url]) => url.includes(part)).map(([, , options]) => options.body && JSON.parse(options.body));

  beforeEach(() => {
    get = jest.fn();
    post = jest.fn(async () => reply({ status: 201, body: { Id: 9 } }));
    store = new SharePointRequestStore({ get, post } as unknown as SPHttpClient, 'https://contoso.sharepoint.com/sites/it/');
  });

  const onGet = (routes: Readonly<Record<string, Reply>>): void => {
    get.mockImplementation(async (url: string) => {
      const route = Object.keys(routes).find((part) => url.includes(part));
      return reply(route ? routes[route] : { status: 404 });
    });
  };

  it('reads requests and tells a missing list apart from a failure', async () => {
    onGet({ '/items?': { body: { value: [ITEM] } } });
    expect(await store.load()).toEqual([
      { id: 3, title: 'Leak', details: '', location: 'Kitchen', priority: 'Urgent', status: 'New', assignee: '', reportedOn: '2026-01-01T00:00:00Z', version: '"5"' }
    ]);
    onGet({});
    expect(await store.load()).toBeUndefined();
    onGet({ '/items?': { status: 403 } });
    await expect(store.load()).rejects.toMatchObject({ code: 'PERMISSION_DENIED' });
  });

  it('creates the list, its columns and the samples', async () => {
    onGet({ '/fields?': { body: { value: [{ InternalName: 'Title' }] } } });
    await store.setUp(samples);
    expect(post.mock.calls[0][0]).toBe('https://contoso.sharepoint.com/sites/it/_api/web/lists');
    expect(posted('createfieldasxml')).toHaveLength(7);
    expect(posted('/items')).toHaveLength(samples.length);
  });

  it('finishes a setup that was interrupted without adding samples twice', async () => {
    onGet({
      '/fields?': { body: { value: [{ InternalName: 'HdDetails' }, { InternalName: 'HdStatus' }] } },
      '?$select=Description': { body: { Description: OWN_DESCRIPTION, ItemCount: 2 } }
    });
    await store.setUp(samples);
    expect(posted('createfieldasxml')).toHaveLength(5);
    expect(posted('/items')).toHaveLength(0);
  });

  it('never touches a list that belongs to somebody else', async () => {
    onGet({ '?$select=Description': { body: { Description: 'Real tickets', ItemCount: 40 } } });
    await expect(store.setUp(samples)).rejects.toMatchObject({ code: 'CONFLICT' });
    await expect(store.reset(samples)).rejects.toMatchObject({ code: 'CONFLICT' });
    expect(post).not.toHaveBeenCalled();
  });

  it('recycles rather than deletes on reset', async () => {
    onGet({ '/items?': { body: { value: [ITEM] } }, '?$select=Description': { body: { Description: OWN_DESCRIPTION } } });
    await store.reset(samples);
    expect(post.mock.calls[0][0]).toContain('/items(3)/recycle');
    expect(post.mock.calls.some(([, , options]) => options.headers['X-HTTP-Method'] === 'DELETE')).toBe(false);
    expect(post).toHaveBeenCalledTimes(1 + samples.length);
  });

  it('sets and clears the resolved date with the status', async () => {
    onGet({ '/items(3)': { body: ITEM } });
    await store.update(3, { status: 'Done' }, '"5"');
    await store.update(3, { status: 'New' }, '"5"');
    await store.update(3, { assignee: '' }, '"5"');
    expect(posted('/items(3)')).toEqual([
      { HdStatus: 'Done', HdResolved: expect.any(String) },
      { HdStatus: 'New', HdResolved: null },
      { HdAssignee: '' }
    ]);
    expect(post.mock.calls.map(([, , options]) => options.headers['If-Match'])).toEqual(['"5"', '"5"', '"5"']);
  });

  it('never updates without the version, and reports a newer change as a conflict', async () => {
    await expect(store.update(3, { status: 'Done' }, undefined)).rejects.toMatchObject({ code: 'CONFLICT' });
    expect(post).not.toHaveBeenCalled();
    post.mockResolvedValue(reply({ status: 412 }));
    await expect(store.update(3, { status: 'Done' }, '"4"')).rejects.toMatchObject({ code: 'CONFLICT' });
  });
});
