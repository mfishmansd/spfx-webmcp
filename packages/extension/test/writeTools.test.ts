import { createToolRegistry, type ConfirmationRequest, type ToolRegistry, type ToolResult } from 'spfx-webmcp';
import { createStandardTools } from '../src/tools';
import { context, FakeSharePoint, field, PAGE_PATH, WEB_URL } from './fakeSharePoint';

describe('write tools', () => {
  let registry: ToolRegistry;
  let sharePoint: FakeSharePoint;
  let confirm: jest.Mock<Promise<boolean>, [ConfirmationRequest]>;

  const run = (name: string, input: object): Promise<ToolResult> => registry.execute(name, input);

  beforeEach(() => {
    sharePoint = new FakeSharePoint();
    registry = createToolRegistry();
    registry.configure({ debug: true });
    confirm = jest.fn((_: ConfirmationRequest) => Promise.resolve(true));
    registry.addConfirmationProvider({ confirm });
    createStandardTools(context).forEach((tool) => registry.register(tool, { owner: 'test' }));
    window.history.replaceState(null, '', PAGE_PATH);
  });

  describe('sp.page.setMetadata', () => {
    beforeEach(() => {
      sharePoint
        .withPage({ Title: 'Old title' })
        .on('GET', /getList\('\/sites\/hr\/SitePages'\)\/fields/i, [
          field('Title', 'Text', { Required: true, MaxLength: 255 }),
          field('CanvasContent1', 'Note')
        ])
        .on('POST', /getList\('\/sites\/hr\/SitePages'\)\/items\(7\)$/i, {});
    });

    it('shows the old and new value, then updates the page', async () => {
      expect(await run('sp.page.setMetadata', { values: { Title: 'New title' } })).toEqual({
        ok: true,
        data: { pagePath: PAGE_PATH, url: `${WEB_URL}/SitePages/Welcome.aspx`, updated: ['Title'] }
      });
      expect(confirm.mock.calls[0][0].details).toEqual([
        { label: 'Page', value: PAGE_PATH },
        { label: 'Title', value: 'Old title → New title' }
      ]);
      expect(sharePoint.sent('POST')).toMatchObject([{ body: { Title: 'New title' }, ifMatch: '"3"' }]);
    });

    it('reports a conflict when someone else changed the page while the dialog was open', async () => {
      confirm.mockImplementation(async () => {
        // The page is now at version 4, so only a request for the confirmed version 3 is refused.
        sharePoint
          .override('GET', /getFileByServerRelativePath\(.*\)\/ListItemAllFields/i, { 'odata.etag': '"4"', Id: 7 })
          .override('POST', /items\(7\)$/i, {}, 412);
        return true;
      });
      expect(await run('sp.page.setMetadata', { values: { Title: 'New title' } })).toMatchObject({
        error: { code: 'CONFLICT' }
      });
      expect(sharePoint.sent('POST')).toMatchObject([{ ifMatch: '"3"' }]);
    });

    it.each([undefined, '', '*'])('changes nothing when SharePoint returns the version %j', async (etag) => {
      sharePoint.override('GET', /getFileByServerRelativePath\(.*\)\/ListItemAllFields/i, { 'odata.etag': etag, Id: 7 });
      expect(await run('sp.page.setMetadata', { values: { Title: 'New title' } })).toMatchObject({
        error: { code: 'CONFLICT' }
      });
      expect(confirm).not.toHaveBeenCalled();
      expect(sharePoint.sent('POST')).toEqual([]);
    });

    it('does not accept a page version from the agent', async () => {
      expect(await run('sp.page.setMetadata', { values: { Title: 'New' }, etag: '*' })).toMatchObject({
        error: { code: 'INVALID_INPUT' }
      });
      expect(confirm).not.toHaveBeenCalled();
    });

    it('changes the confirmed page even if the user navigates while the dialog is open', async () => {
      confirm.mockImplementation(async () => {
        window.history.replaceState(null, '', '/sites/hr/SitePages/Other.aspx');
        return true;
      });
      expect(await run('sp.page.setMetadata', { values: { Title: 'New title' } })).toMatchObject({
        data: { pagePath: PAGE_PATH }
      });
      expect(sharePoint.requests.some(({ url }) => url.includes('Other.aspx'))).toBe(false);
    });

    it('sends nothing when the user declines', async () => {
      confirm.mockResolvedValue(false);
      expect(await run('sp.page.setMetadata', { values: { Title: 'New' } })).toMatchObject({
        error: { code: 'USER_DECLINED' }
      });
      expect(sharePoint.sent('POST')).toEqual([]);
    });

    it.each([
      ['page structure', { CanvasContent1: '[]' }, /no editable column/],
      ['a required column being cleared', { Title: null }, /required/],
      ['text that is too long', { Title: 'x'.repeat(256) }, /255/]
    ])('rejects %s before asking the user', async (_, values, message) => {
      expect(await run('sp.page.setMetadata', { values })).toMatchObject({
        error: { code: 'INVALID_INPUT', message: expect.stringMatching(message) }
      });
      expect(confirm).not.toHaveBeenCalled();
    });
  });

  describe('sp.list.addItem', () => {
    const list = { Id: 'list-id', Title: 'Tasks', BaseType: 0, DefaultDisplayFormUrl: '/sites/hr/Lists/Tasks/DispForm.aspx' };
    const listId = '33333333-3333-3333-3333-333333333333';

    const withList = (overrides: object = {}): void => {
      sharePoint
        .on('GET', /\/fields\?/, [
          field('Title', 'Text', { Required: true }),
          field('Due', 'DateTime', { DisplayFormat: 0 }),
          field('_Priority', 'Choice', { Title: 'Priority', EntityPropertyName: 'OData__Priority', Choices: ['High', 'Low'] }),
          field('Owner', 'User')
        ])
        .on('GET', /^web\/lists/, { ...list, Id: listId, ...overrides })
        .on('POST', `web/lists('${listId}')/items`, { Id: 12 });
    };

    it('converts values and creates the item', async () => {
      withList();
      const values = { Title: 'Order laptop', Due: '2026-12-31', Priority: 'High', Owner: 9 };
      expect(await run('sp.list.addItem', { list: 'Tasks', values })).toEqual({
        ok: true,
        data: { id: 12, list: 'Tasks', url: `${WEB_URL}/Lists/Tasks/DispForm.aspx?ID=12` }
      });
      expect(sharePoint.sent('POST')[0].body).toEqual({
        Title: 'Order laptop',
        Due: '2026-12-31T12:00:00Z',
        OData__Priority: 'High',
        OwnerId: 9
      });
      expect(confirm.mock.calls[0][0]).toMatchObject({
        summary: 'Add an item to the list "Tasks"',
        details: expect.arrayContaining([{ label: 'Priority', value: 'High' }])
      });
    });

    it.each([
      [{ Due: '2026-12-31' }, /required: Title/],
      [{ Title: 'x', Priority: 'Urgent' }, /allows only: High, Low/],
      [{ Title: 'x', Due: '2026-02-30' }, /needs a date/],
      [{ Title: 'x', Owner: 'Ada' }, /user id or an email address/],
      [{ Title: 'x', Nope: 1 }, /Editable columns: Title, Due, _Priority, Owner/]
    ])('rejects %j before asking the user', async (values, message) => {
      withList();
      expect(await run('sp.list.addItem', { list: 'Tasks', values })).toMatchObject({
        error: { code: 'INVALID_INPUT', message: expect.stringMatching(message) }
      });
      expect(confirm).not.toHaveBeenCalled();
    });

    it('adds people given by email address to the site after the user confirms', async () => {
      withList();
      sharePoint.on('POST', 'web/ensureuser', { Id: 31 });
      confirm.mockImplementation(async () => {
        expect(sharePoint.sent('POST')).toEqual([]);
        return true;
      });
      expect(await run('sp.list.addItem', { list: 'Tasks', values: { Title: 'x', Owner: 'Ada@contoso.com' } })).toMatchObject({
        ok: true
      });
      expect(confirm.mock.calls[0][0].details).toContainEqual({ label: 'Owner', value: 'Ada@contoso.com' });
      expect(sharePoint.sent('POST')).toMatchObject([
        { url: 'web/ensureuser', body: { logonName: 'Ada@contoso.com' } },
        { body: { Title: 'x', OwnerId: 31 } }
      ]);
    });

    it('writes nothing when a person cannot be found', async () => {
      withList();
      sharePoint.on('POST', 'web/ensureuser', { 'odata.error': {} }, 500);
      expect(await run('sp.list.addItem', { list: 'Tasks', values: { Title: 'x', Owner: 'nobody@contoso.com' } })).toMatchObject({
        error: { code: 'NOT_FOUND', message: expect.stringContaining('nobody@contoso.com') }
      });
      expect(sharePoint.sent('POST').filter(({ url }) => url.includes('/items'))).toEqual([]);
    });

    it('refuses document libraries', async () => {
      withList({ BaseType: 1 });
      expect(await run('sp.list.addItem', { list: 'Documents', values: { Title: 'x' } })).toMatchObject({
        error: { code: 'INVALID_INPUT', message: expect.stringContaining('library') }
      });
    });
  });

  describe('sp.list.updateItem', () => {
    const listId = '33333333-3333-3333-3333-333333333333';

    beforeEach(() => {
      sharePoint
        .on('GET', /\/fields\?/, [
          field('Title', 'Text', { Required: true }),
          field('Status', 'Choice', { Choices: ['Open', 'Resolved'] }),
          field('Owner', 'User')
        ])
        .on('GET', /items\(42\)\/FieldValuesAsText/i, { Title: 'Printer jam', Status: 'Open', Owner: 'Ada Lovelace' })
        .on('GET', /items\(42\)\?/i, { 'odata.etag': '"4"', Id: 42 })
        .on('GET', /^web\/lists/, {
          Id: listId,
          Title: 'Tickets',
          DefaultDisplayFormUrl: '/sites/hr/Lists/Tickets/DispForm.aspx'
        })
        .on('POST', `web/lists('${listId}')/items(42)`, {});
    });

    it('shows old and new values, then updates the version the user saw', async () => {
      expect(await run('sp.list.updateItem', { list: 'Tickets', itemId: 42, values: { Status: 'Resolved' } })).toEqual({
        ok: true,
        data: {
          id: 42,
          list: 'Tickets',
          url: `${WEB_URL}/Lists/Tickets/DispForm.aspx?ID=42`,
          updated: ['Status']
        }
      });
      expect(confirm.mock.calls[0][0]).toMatchObject({
        summary: 'Update a column of "Printer jam" in "Tickets"',
        details: [
          { label: 'Site', value: WEB_URL },
          { label: 'Item', value: 'Printer jam (id 42)' },
          { label: 'Status', value: 'Open → Resolved' }
        ]
      });
      expect(sharePoint.sent('POST')).toMatchObject([{ body: { Status: 'Resolved' }, ifMatch: '"4"' }]);
    });

    it.each([undefined, '', '*'])('changes nothing when SharePoint returns the version %j', async (etag) => {
      sharePoint.override('GET', /items\(42\)\?/i, { 'odata.etag': etag, Id: 42 });
      expect(await run('sp.list.updateItem', { list: 'Tickets', itemId: 42, values: { Status: 'Resolved' } })).toMatchObject({
        error: { code: 'CONFLICT' }
      });
      expect(confirm).not.toHaveBeenCalled();
      expect(sharePoint.sent('POST')).toEqual([]);
    });

    it('reports a conflict when someone else changed the item meanwhile', async () => {
      sharePoint.override('POST', /items\(42\)$/, {}, 412);
      expect(await run('sp.list.updateItem', { list: 'Tickets', itemId: 42, values: { Status: 'Resolved' } })).toMatchObject({
        error: { code: 'CONFLICT' }
      });
    });

    it('sends nothing when the user declines', async () => {
      confirm.mockResolvedValue(false);
      await run('sp.list.updateItem', { list: 'Tickets', itemId: 42, values: { Status: 'Resolved' } });
      expect(sharePoint.sent('POST')).toEqual([]);
    });

    it.each([
      [{ Status: 'Closed' }, /allows only: Open, Resolved/],
      [{ Title: null }, /required/],
      [{ Nope: 1 }, /no editable column/]
    ])('rejects %j before asking the user', async (values, message) => {
      expect(await run('sp.list.updateItem', { list: 'Tickets', itemId: 42, values })).toMatchObject({
        error: { code: 'INVALID_INPUT', message: expect.stringMatching(message) }
      });
      expect(confirm).not.toHaveBeenCalled();
    });

    it('says when the item does not exist', async () => {
      sharePoint.override('GET', /items\(43\)/i, {}, 404);
      expect(await run('sp.list.updateItem', { list: 'Tickets', itemId: 43, values: { Status: 'Resolved' } })).toMatchObject({
        error: { code: 'NOT_FOUND' }
      });
      expect(confirm).not.toHaveBeenCalled();
    });
  });

  describe('sp.page.createFromTemplate', () => {
    const template = { Name: 'News.aspx', Title: 'News layout', ServerRelativeUrl: '/sites/hr/SitePages/Templates/News.aspx' };
    const pageJson = (Id: number): object => ({
      Id,
      Title: 'x',
      PageLayoutType: 'Article',
      CanvasContent1: '[]',
      LayoutWebpartsContent: '[]',
      BannerImageUrl: '',
      IsPageCheckedOutToCurrentUser: true
    });

    // PnPjs reads these annotations to address the entity.
    const entity = (path: string, properties: object): object => ({
      'odata.metadata': `${WEB_URL}/_api/$metadata#SP.ListData.SitePagesItems/@Element`,
      'odata.editLink': `Web/Lists(guid'1')/${path}`,
      ...properties
    });

    const withTemplates = (pageExists: boolean): void => {
      sharePoint
        .on('GET', /SitePages\/Templates'\)\/files/i, [template])
        .on('GET', /Holiday-plan.aspx'\)\?\$select=Exists/, { Exists: pageExists })
        .on('GET', /getFileByServerRelativePath\(.*\)\/ListItemAllFields/i, entity('Items(3)', { Id: 3 }))
        .on('GET', /Items\(3\)/i, entity('Items(3)', { Id: 3, CommentsDisabled: false }))
        .on('GET', 'sitepages/pages(3)', pageJson(3))
        .on('POST', /^sitepages\/pages$/i, pageJson(20))
        .on('POST', /^sitepages\/pages\(20\)\/savepage$/i, true)
        .on('GET', 'sitepages/pages(20)', pageJson(20))
        .on('POST', /EnsureClientRenderedSitePagesLibrary/i, { 'odata.id': `${WEB_URL}/_api/Web/Lists(guid'1')`, EnableMinorVersions: true })
        .on('GET', /Items\(20\)/i, entity('Items(20)', { Id: 20, FileRef: '/sites/hr/SitePages/Holiday-plan.aspx' }));
    };

    it('creates a draft and never publishes it', async () => {
      withTemplates(false);
      expect(await run('sp.page.createFromTemplate', { template: 'news layout', title: 'Holiday: plan?' })).toEqual({
        ok: true,
        data: {
          pagePath: '/sites/hr/SitePages/Holiday-plan.aspx',
          url: `${WEB_URL}/SitePages/Holiday-plan.aspx`,
          title: 'Holiday: plan?',
          isDraft: true
        }
      });
      expect(confirm.mock.calls[0][0].details).toContainEqual({
        label: 'Address',
        value: '/sites/hr/SitePages/Holiday-plan.aspx'
      });
      expect(sharePoint.sent('POST').some(({ url }) => /\/publish$/i.test(url))).toBe(false);
      expect(sharePoint.sent('POST').filter(({ url }) => /savepage$/i.test(url)).pop()!.body).toMatchObject({
        Title: 'Holiday: plan?'
      });
    });

    it('does not touch an existing page', async () => {
      withTemplates(true);
      expect(await run('sp.page.createFromTemplate', { template: 'News', title: 'Holiday plan' })).toMatchObject({
        error: { code: 'CONFLICT' }
      });
      expect(confirm).not.toHaveBeenCalled();
      expect(sharePoint.sent('POST')).toEqual([]);
    });

    it('lists the templates when the name is wrong', async () => {
      withTemplates(false);
      expect(await run('sp.page.createFromTemplate', { template: 'Nope', title: 'x' })).toMatchObject({
        error: { code: 'NOT_FOUND', message: expect.stringContaining('News.aspx') }
      });
    });

    it('explains when the site has no templates', async () => {
      sharePoint.on('GET', /Templates/, {}, 404);
      expect(await run('sp.page.createFromTemplate', { template: 'News', title: 'x' })).toMatchObject({
        error: { code: 'NOT_FOUND', message: expect.stringContaining('no page templates') }
      });
    });
  });
});
