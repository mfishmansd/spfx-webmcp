jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }), { virtual: true });

import type { SPHttpClient } from '@microsoft/sp-http';
import { ListDataProvider } from '../src/webparts/chartExplorer/listData';

const field = (InternalName: string, TypeAsString: string, EntityPropertyName = InternalName): object => ({
  InternalName,
  EntityPropertyName,
  Title: InternalName,
  TypeAsString
});
const FIELDS = [field('Owner', 'User'), field('Paid', 'Boolean'), field('_Secret', 'Text'), field('Odd', 'Computed'), field('_x0031_st', 'Number', 'OData__x0031_st'), field('Cost', 'Currency')];

describe('ListDataProvider', () => {
  const get = jest.fn();
  const provider = (): ListDataProvider => new ListDataProvider({ get } as unknown as SPHttpClient, 'https://contoso.example/sites/a/');
  const reply = (body: object, status = 200): object => ({ ok: status < 400, status, json: async () => body });

  it('offers only columns that can be charted', async () => {
    get.mockResolvedValueOnce(reply({ value: FIELDS }));
    expect((await provider().getColumns('1')).map(({ name, type }) => [name, type])).toEqual([['Owner', 'text'], ['Paid', 'text'], ['Cost', 'number']]);
  });

  it('reads all pages and flattens people, yes/no and empty values', async () => {
    get
      .mockResolvedValueOnce(reply({ value: FIELDS }))
      .mockResolvedValueOnce(reply({ value: [{ Owner: { Title: 'Avery' }, Paid: true, Cost: 3 }], '@odata.nextLink': 'https://contoso.example/next' }))
      .mockResolvedValueOnce(reply({ value: [{ Owner: null, Paid: false, Cost: null }] }));
    const lists = provider();
    const result = await lists.getRows('1', await lists.getColumns('1'));
    expect(result).toEqual({
      rows: [{ Owner: 'Avery', Paid: 'Yes', Cost: 3 }, { Owner: undefined, Paid: 'No', Cost: undefined }],
      isComplete: true
    });
    expect(get.mock.calls[1][0]).toContain('$select=Id,Owner/Title,Paid,Cost&$top=1000&$expand=Owner');
    expect(get.mock.calls[2][0]).toBe('https://contoso.example/next');
  });

  it('stops at 5,000 rows and says so', async () => {
    get.mockResolvedValueOnce(reply({ value: FIELDS }));
    get.mockResolvedValue(reply({ value: Array.from({ length: 1000 }, () => ({ Cost: 1 })), '@odata.nextLink': 'next' }));
    const lists = provider();
    const { rows, isComplete } = await lists.getRows('1', await lists.getColumns('1'));
    expect([rows.length, isComplete]).toEqual([5000, false]);
  });

  it('never repeats what SharePoint said, and tries again after a failure', async () => {
    const lists = provider();
    get.mockResolvedValueOnce(reply({ error: 'internal detail' }, 403));
    await expect(lists.getColumns('1')).rejects.toMatchObject({ code: 'PERMISSION_DENIED', message: expect.not.stringContaining('internal') });
    get.mockResolvedValueOnce(reply({ value: FIELDS }));
    await expect(lists.getColumns('1')).resolves.toHaveLength(3);
  });
});
