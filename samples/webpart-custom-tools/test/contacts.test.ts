jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));

import type { SPHttpClient } from '@microsoft/sp-http';
import { createToolRegistry } from 'spfx-webmcp';
import { getContacts } from '../src/webparts/teamContacts/contacts';
import { createContactsTool } from '../src/webparts/teamContacts/contactsTool';

const registryFor = (response: object): { registry: ReturnType<typeof createToolRegistry>; get: jest.Mock } => {
  const get = jest.fn().mockResolvedValue(response);
  const registry = createToolRegistry();
  const load = (): ReturnType<typeof getContacts> =>
    getContacts({ get } as unknown as SPHttpClient, 'https://contoso.sharepoint.com/sites/hr');
  registry.register(createContactsTool(load), { owner: 'sample' });
  return { registry, get };
};

describe('contacts.team.list', () => {
  const ok = {
    ok: true,
    json: async () => ({
      value: [
        { Title: 'Grace', Email: 'grace@contoso.com' },
        { Title: 'System Account', Email: '' },
        { Title: 'Ada', Email: 'ada@contoso.com' }
      ]
    })
  };

  it('returns sorted people with an address', async () => {
    const { registry, get } = registryFor(ok);
    expect(await registry.execute('contacts.team.list')).toEqual({
      ok: true,
      data: {
        total: 2,
        contacts: [
          { name: 'Ada', email: 'ada@contoso.com' },
          { name: 'Grace', email: 'grace@contoso.com' }
        ]
      }
    });
    expect(get.mock.calls[0][0]).toContain('https://contoso.sharepoint.com/sites/hr/_api/web/siteusers');
  });

  it('searches names and addresses', async () => {
    const { registry } = registryFor(ok);
    expect(await registry.execute('contacts.team.list', { search: ' GRACE@ ' })).toMatchObject({
      data: { contacts: [{ name: 'Grace' }] }
    });
  });

  it('explains a missing permission', async () => {
    const { registry } = registryFor({ ok: false, status: 403 });
    expect(await registry.execute('contacts.team.list')).toMatchObject({ error: { code: 'PERMISSION_DENIED' } });
  });
});
