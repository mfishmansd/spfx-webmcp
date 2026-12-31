import { createToolRegistry, type ToolRegistry, type ToolResult } from 'spfx-webmcp';
import { createStandardTools } from '../src/tools';
import { context, FakeSharePoint, field, PAGE_PATH, WEB_URL } from './fakeSharePoint';

describe('read tools', () => {
  let registry: ToolRegistry;
  let sharePoint: FakeSharePoint;

  const run = (name: string, input?: object): Promise<ToolResult> => registry.execute(name, input);

  beforeEach(() => {
    sharePoint = new FakeSharePoint();
    registry = createToolRegistry();
    registry.configure({ debug: true });
    createStandardTools(context).forEach((tool) => registry.register(tool, { owner: 'test' }));
    window.history.replaceState(null, '', PAGE_PATH);
    document.title = 'Browser title';
  });

  describe('sp.page.getCurrent', () => {
    const withContent = (html: string): void => {
      sharePoint.withPage().on('GET', 'sitepages/pages(7)', {
        Title: 'Welcome',
        Description: 'Start here',
        CanvasContent1: JSON.stringify([
          { controlType: 4, innerHTML: html },
          { controlType: 3, webPartData: { serverProcessedContent: { searchablePlainTexts: { title: 'Quick links' } } } },
          { controlType: 0 }
        ])
      });
    };

    it('returns the page with its text', async () => {
      withContent('<h2>Hello</h2><p>First&nbsp;day</p><script>alert(1)</script>');
      expect(await run('sp.page.getCurrent')).toEqual({
        ok: true,
        data: {
          isSitePage: true,
          title: 'Welcome',
          url: `${WEB_URL}/SitePages/Welcome.aspx`,
          pagePath: PAGE_PATH,
          description: 'Start here',
          site: { title: 'HR', url: WEB_URL },
          text: 'Hello\nFirst day\n\nQuick links',
          totalChars: 28
        }
      });
    });

    it('returns long text in parts', async () => {
      withContent(`<p>${'a'.repeat(2000)}</p>`);
      const first = (await run('sp.page.getCurrent')) as { data: { text: string; nextOffset: number } };
      expect(first.data.text).toHaveLength(1500);
      expect(first.data.nextOffset).toBe(1500);

      const second = (await run('sp.page.getCurrent', { offset: 1500 })) as { data: object };
      expect(second.data).toMatchObject({ totalChars: 2013 });
      expect(second.data).not.toHaveProperty('nextOffset');
    });

    it('finds the home page when the address is the site itself', async () => {
      window.history.replaceState(null, '', '/sites/hr/');
      sharePoint.on('GET', 'web/rootFolder', { WelcomePage: 'SitePages/Home.aspx' });
      withContent('<p>Home</p>');
      expect(await run('sp.page.getCurrent')).toMatchObject({ data: { pagePath: '/sites/hr/SitePages/Home.aspx' } });
    });

    it('describes pages that are not site pages without calling SharePoint', async () => {
      window.history.replaceState(null, '', '/sites/hr/Lists/Tasks/AllItems.aspx?viewid=1');
      expect(await run('sp.page.getCurrent')).toMatchObject({
        data: { isSitePage: false, title: 'Browser title', url: `${WEB_URL}/Lists/Tasks/AllItems.aspx` }
      });
      expect(sharePoint.requests).toEqual([]);
    });

    it('does not mistake a view of the pages library for a page', async () => {
      document.title = 'Site Pages';
      window.history.replaceState(null, '', '/sites/hr/SitePages/Forms/ByAuthor.aspx');
      expect(await run('sp.page.getCurrent')).toMatchObject({ data: { isSitePage: false, title: 'Site Pages' } });
      expect(sharePoint.requests).toEqual([]);
    });
  });

  describe('sp.page.getMetadata', () => {
    it('returns details and editable columns only', async () => {
      sharePoint
        .withPage({ Title: 'Welcome', My_x005f_Field: 'Blue' })
        .on('GET', /items\(7\)\?/, {
          Created: '2026-01-01T00:00:00Z',
          Modified: '2026-02-01T00:00:00Z',
          Author: { Title: 'Ada' },
          Editor: { Title: 'Grace' }
        })
        .on('GET', /getFileByServerRelativePath\(.*\)\?/i, { MajorVersion: 2, MinorVersion: 1 })
        .on('GET', /getList\('\/sites\/hr\/SitePages'\)\/fields/i, [
          field('Title', 'Text', { Required: true }),
          field('My_Field', 'Choice', { Choices: ['Blue', 'Red'] }),
          field('CanvasContent1', 'Note'),
          field('ContentType', 'Computed')
        ]);

      expect(await run('sp.page.getMetadata')).toEqual({
        ok: true,
        data: {
          pagePath: PAGE_PATH,
          url: `${WEB_URL}/SitePages/Welcome.aspx`,
          createdBy: 'Ada',
          created: '2026-01-01T00:00:00+00:00',
          modifiedBy: 'Grace',
          modified: '2026-02-01T00:00:00+00:00',
          timeZone: '(UTC) Coordinated Universal Time',
          version: '2.1',
          isDraft: true,
          columns: [
            { name: 'Title', title: 'Title', type: 'Text', value: 'Welcome', required: true },
            { name: 'My_Field', title: 'My_Field', type: 'Choice', value: 'Blue', choices: ['Blue', 'Red'] }
          ]
        }
      });
    });

    it.each(['/sites/finance/SitePages/Home.aspx', '/sites/hr/SitePages/../../x/SitePages/a.aspx', '/sites/hr/Docs/a.aspx'])(
      'rejects %s, which is outside this site\'s pages',
      async (pagePath) => {
        expect(await run('sp.page.getMetadata', { pagePath })).toMatchObject({ error: { code: 'INVALID_INPUT' } });
        expect(sharePoint.requests).toEqual([]);
      }
    );
  });

  describe('sp.search.query', () => {
    const respond = (total: number): void => {
      const cells = [
        { Key: 'Title', Value: 'Budget' },
        { Key: 'Path', Value: `${WEB_URL}/budget.xlsx` },
        { Key: 'HitHighlightedSummary', Value: 'The <c0>budget</c0><ddd/>for 2026' }
      ];
      sharePoint.on('POST', 'search/postquery', {
        PrimaryQueryResult: { RelevantResults: { TotalRows: total, RowCount: 1, Table: { Rows: [{ Cells: cells }] } } }
      });
    };

    it('returns cleaned results', async () => {
      respond(1);
      expect(await run('sp.search.query', { query: 'budget' })).toEqual({
        ok: true,
        data: {
          totalResults: 1,
          timeZone: '(UTC) Coordinated Universal Time',
          results: [
            { title: 'Budget', url: `${WEB_URL}/budget.xlsx`, summary: 'The budget… for 2026', author: '', modified: '', fileType: '' }
          ]
        }
      });
      expect(sharePoint.requests[0].body).toMatchObject({ request: { Querytext: 'budget', RowLimit: 5 } });
    });

    it('limits the search to this site and offers the next page', async () => {
      respond(9);
      expect(await run('sp.search.query', { query: 'a OR b', scope: 'site', top: 1, startRow: 3 })).toMatchObject({
        data: { nextStartRow: 4 }
      });
      expect(sharePoint.requests[0].body).toMatchObject({
        request: { Querytext: `(a OR b) path:"${WEB_URL}/"`, RowLimit: 1, StartRow: 3 }
      });
    });

    it.each(['a) OR (b', '(a OR b', 'a OR b)', '"a OR b'])(
      'refuses %j for this site, since it could escape the site filter',
      async (query) => {
        expect(await run('sp.search.query', { query, scope: 'site' })).toMatchObject({
          error: { code: 'INVALID_INPUT', message: expect.stringContaining('closed') }
        });
        expect(sharePoint.requests).toEqual([]);
      }
    );

    it('allows parentheses that nest, and any inside quoted phrases', async () => {
      respond(1);
      const query = '(budget OR forecast) AND ("Q4 (draft)" OR title:plan)';
      expect(await run('sp.search.query', { query, scope: 'site' })).toMatchObject({ ok: true });
      expect(sharePoint.requests[0].body).toMatchObject({ request: { Querytext: `(${query}) path:"${WEB_URL}/"` } });
    });

    it('does not check queries across the tenant, which have no filter to escape', async () => {
      respond(1);
      expect(await run('sp.search.query', { query: 'a) OR (b' })).toMatchObject({ ok: true });
    });
  });

  describe('sp.list.query', () => {
    it('gives date columns in the site time zone, in one batched request', async () => {
      sharePoint.timeZone('(UTC-05:00) Eastern Time (US and Canada)', -5 * 60).on('GET', /items/, [
        { Id: 1, Title: '2026-12-01T10:00:00Z', Due: '2026-12-01T10:00:00Z', Modified: '2026-12-02T15:30:00Z' },
        { Id: 2, Title: 'Not a date', Due: null, Modified: '2026-12-01T10:00:00Z' }
      ]);

      expect(await run('sp.list.query', { list: 'Tasks', fields: ['Title', 'Due', 'Modified'] })).toEqual({
        ok: true,
        data: {
          items: [
            {
              Id: 1,
              Title: '2026-12-01T05:00:00-05:00',
              Due: '2026-12-01T05:00:00-05:00',
              Modified: '2026-12-02T10:30:00-05:00'
            },
            { Id: 2, Title: 'Not a date', Due: null, Modified: '2026-12-01T05:00:00-05:00' }
          ],
          hasMore: false,
          timeZone: '(UTC-05:00) Eastern Time (US and Canada)'
        }
      });
      expect(sharePoint.batches).toBe(1);
    });

    it('makes no time zone request when no column holds a time', async () => {
      sharePoint.on('GET', /items/, [{ Id: 1, Title: 'Plain' }]);
      expect(await run('sp.list.query', { list: 'Tasks', fields: ['Title'] })).toEqual({
        ok: true,
        data: { items: [{ Id: 1, Title: 'Plain' }], hasMore: false }
      });
      expect(sharePoint.batches).toBe(0);
    });

    it('selects, expands, filters and pages', async () => {
      sharePoint.on('GET', "web/lists/getByTitle('Bob''s tasks')/items", [
        { 'odata.type': 'SP.Data.TasksItem', Id: 5, Status: 'Open', Owner: { 'odata.id': 'x', Title: 'Ada' } },
        { Id: 6, Status: 'Open', Owner: null },
        { Id: 8, Status: 'Open', Owner: null }
      ]);

      const result = await run('sp.list.query', {
        list: "Bob's tasks",
        fields: ['Status', 'Owner/Title'],
        filter: "Status eq 'Open' or Status eq 'New'",
        top: 2,
        afterId: 4
      });

      expect(result).toEqual({
        ok: true,
        data: {
          items: [
            { Id: 5, Status: 'Open', 'Owner/Title': 'Ada' },
            { Id: 6, Status: 'Open', 'Owner/Title': null }
          ],
          hasMore: true,
          nextAfterId: 6
        }
      });
      const query = new URLSearchParams(sharePoint.requests[0].url.split('?')[1]);
      expect(Object.fromEntries(query)).toMatchObject({
        $select: 'Id,Status,Owner/Title',
        $expand: 'Owner',
        $filter: "Id gt 4 and (Status eq 'Open' or Status eq 'New')",
        $top: '3',
        $orderby: 'Id asc'
      });
    });

    it('addresses a list by id', async () => {
      const id = '22222222-2222-2222-2222-222222222222';
      sharePoint.on('GET', `web/lists('${id}')/items`, []);
      expect(await run('sp.list.query', { list: id })).toEqual({ ok: true, data: { items: [], hasMore: false } });
    });

    it('rejects column names that could change the query', async () => {
      expect(await run('sp.list.query', { list: 'Tasks', fields: ['Title&$top=5000'] })).toMatchObject({
        error: { code: 'INVALID_INPUT' }
      });
      expect(await run('sp.list.query', { list: 'Tasks', afterId: 1, orderBy: 'Title' })).toMatchObject({
        error: { code: 'INVALID_INPUT' }
      });
      expect(sharePoint.requests).toEqual([]);
    });

    it('reports failures without the response body', async () => {
      const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);
      sharePoint.on('GET', 'web/lists', { 'odata.error': { message: 'secret stack trace' } }, 403);
      const result = await run('sp.list.query', { list: 'Tasks' });
      expect(result).toEqual({
        ok: false,
        error: { code: 'PERMISSION_DENIED', message: 'The current user does not have permission to do this.' }
      });
      expect(JSON.stringify(error.mock.calls)).not.toContain('secret');
      error.mockRestore();
    });
  });

  describe('sp.user.checkPermission', () => {
    // EditListItems is bit 3 of the low mask.
    it.each([
      ['4', true],
      ['1', false]
    ])('reads the permission mask %s as %s', async (Low, allowed) => {
      sharePoint.on('GET', "web/lists/getByTitle('Tasks')/items(3)/EffectiveBasePermissions", { High: '0', Low });
      expect(
        await run('sp.user.checkPermission', { permission: 'edit', target: 'item', list: 'Tasks', itemId: 3 })
      ).toEqual({ ok: true, data: { permission: 'edit', target: 'item', allowed } });
    });

    it('checks the site and the current page', async () => {
      sharePoint
        .withPage()
        .on('GET', 'web/EffectiveBasePermissions', { High: '0', Low: '0' })
        .on('GET', /Items\(7\)\/effectiveBasePermissions/i, { High: '0', Low: '4' });
      expect(await run('sp.user.checkPermission', { permission: 'manageSite', target: 'site' })).toMatchObject({
        data: { allowed: false }
      });
      expect(await run('sp.user.checkPermission', { permission: 'edit', target: 'page' })).toMatchObject({
        data: { allowed: true }
      });
    });

    it('asks for the list when it is missing', async () => {
      expect(await run('sp.user.checkPermission', { permission: 'edit', target: 'item', list: 'Tasks' })).toMatchObject({
        error: { code: 'INVALID_INPUT', message: 'Provide list and itemId.' }
      });
    });
  });

  it('sp.site.getInfo returns the site and its lists', async () => {
    sharePoint
      .on('GET', 'web/lists', [
        { Id: 'a', Title: 'Documents', BaseType: 1, ItemCount: 4 },
        { Id: 'b', Title: 'Tasks', BaseType: 0, ItemCount: 2 }
      ])
      .on('GET', 'web', { Title: 'HR', Description: '', Url: WEB_URL, Created: '2026-01-01T00:00:00.06', Language: 1033 })
      .on('GET', 'site', { GroupId: '00000000-0000-0000-0000-000000000000', IsHubSite: false });

    expect(await run('sp.site.getInfo')).toEqual({
      ok: true,
      data: {
        title: 'HR',
        description: '',
        url: WEB_URL,
        created: '2026-01-01T00:00:00+00:00',
        timeZone: '(UTC) Coordinated Universal Time',
        language: 1033,
        isHubSite: false,
        isGroupConnected: false,
        lists: [
          { id: 'a', title: 'Documents', type: 'library', itemCount: 4 },
          { id: 'b', title: 'Tasks', type: 'list', itemCount: 2 }
        ]
      }
    });
  });

  describe('sp.site.getAccess', () => {
    const user = (Title: string, LoginName: string, extra: object = {}): object => ({
      Id: 1,
      Title,
      LoginName,
      PrincipalType: 1,
      Email: `${Title.toLowerCase()}@contoso.com`,
      ...extra
    });
    const role = (Name: string, RoleTypeKind: number, Hidden: boolean = false): object => ({
      Name,
      RoleTypeKind,
      Hidden
    });

    it('returns admins, groups with members, direct access and lists with their own permissions', async () => {
      sharePoint
        .on('GET', /^web\/roleassignments\?\$expand=Member\/Users,RoleDefinitionBindings&\$top=500$/i, [
          {
            Member: {
              Id: 3,
              Title: 'HR Owners',
              LoginName: 'HR Owners',
              PrincipalType: 8,
              Users: [
                user('Ada', 'i:0#.f|membership|ada@contoso.com'),
                { Id: 9, Title: 'HR Owners', LoginName: 'c:0o.c|federateddirectoryclaimprovider|1234_o', PrincipalType: 4 }
              ]
            },
            RoleDefinitionBindings: [role('Full Control', 5)]
          },
          {
            Member: { Id: 4, Title: 'Everyone except external users', LoginName: 'c:0-.f|rolemanager|spo-grid-all-users/1', PrincipalType: 4 },
            RoleDefinitionBindings: [role('Read', 2)]
          },
          {
            Member: user('Guest', 'i:0#.f|membership|guest_fabrikam.com#ext#@contoso.onmicrosoft.com'),
            RoleDefinitionBindings: [role('Edit', 6), role('Limited Access', 1, true)]
          },
          {
            Member: { Id: 8, Title: 'SharingLinks.x.OrganizationView.y', LoginName: 'SharingLinks.x', PrincipalType: 8, Users: [] },
            RoleDefinitionBindings: [role('Limited Access', 1, true)]
          }
        ])
        .on('GET', /^web\/siteusers\?\$filter=IsSiteAdmin\+eq\+true/i, [user('Ada', 'i:0#.f|membership|ada@contoso.com')])
        .on('GET', 'web/lists', [
          { Id: 'a', Title: 'Documents', HasUniqueRoleAssignments: false },
          { Id: 'b', Title: 'Salaries', HasUniqueRoleAssignments: true }
        ])
        .on('GET', 'web', { Title: 'HR', HasUniqueRoleAssignments: true });

      expect(await run('sp.site.getAccess')).toEqual({
        ok: true,
        data: {
          scope: { type: 'site', title: 'HR', inheritsFromParentSite: false },
          siteAdmins: [{ name: 'Ada', type: 'user', email: 'ada@contoso.com' }],
          access: [
            {
              name: 'HR Owners',
              type: 'sharePointGroup',
              roles: ['Full Control'],
              members: [
                { name: 'Ada', type: 'user', email: 'ada@contoso.com' },
                { name: 'HR Owners', type: 'microsoft365Group' }
              ]
            },
            { name: 'Everyone except external users', type: 'everyoneExceptExternalUsers', roles: ['Read'] },
            { name: 'Guest', type: 'user', email: 'guest@contoso.com', external: true, roles: ['Edit'] }
          ],
          limitedAccessOnly: 1,
          note: expect.stringMatching(/^Members of Microsoft 365 groups.* sp\.site\.getSharing lists the links\.$/),
          listsWithOwnPermissions: [{ id: 'b', title: 'Salaries' }]
        }
      });
    });

    it('returns one list and says whether it inherits from the site', async () => {
      sharePoint
        .on('GET', "web/lists/getByTitle('Tasks')/roleAssignments", [
          { Member: user('Ada', 'i:0#.f|membership|ada@contoso.com'), RoleDefinitionBindings: [role('Contribute', 3)] }
        ])
        .on('GET', "web/lists/getByTitle('Tasks')", { Title: 'Tasks', HasUniqueRoleAssignments: true });

      expect(await run('sp.site.getAccess', { list: 'Tasks' })).toEqual({
        ok: true,
        data: {
          scope: { type: 'list', title: 'Tasks', inheritsFromSite: false },
          access: [{ name: 'Ada', type: 'user', email: 'ada@contoso.com', roles: ['Contribute'] }]
        }
      });
    });

    it('lists at most 25 members of a group', async () => {
      const Users = Array.from({ length: 26 }, (_, index) => user(`U${index}`, `i:0#.f|membership|u${index}`));
      sharePoint
        .on('GET', 'web/roleAssignments', [
          { Member: { Id: 3, Title: 'Members', LoginName: 'Members', PrincipalType: 8, Users }, RoleDefinitionBindings: [role('Edit', 6)] }
        ])
        .on('GET', 'web/siteUsers', [])
        .on('GET', 'web/lists', [])
        .on('GET', 'web', { Title: 'HR', HasUniqueRoleAssignments: true });
      const result = (await run('sp.site.getAccess')) as { data: { access: { members: object[]; moreMembers: boolean }[] } };
      expect(result.data.access[0].members).toHaveLength(25);
      expect(result.data.access[0].moreMembers).toBe(true);
    });

    it('tells people who may not see permissions that they lack permission', async () => {
      sharePoint
        .on('GET', 'web/roleAssignments', { error: 'secret' }, 403)
        .on('GET', 'web/siteUsers', [])
        .on('GET', 'web/lists', [])
        .on('GET', 'web', { Title: 'HR', HasUniqueRoleAssignments: true });
      expect(await run('sp.site.getAccess')).toMatchObject({ ok: false, error: { code: 'PERMISSION_DENIED' } });
    });
  });

  describe('sp.site.getSharing', () => {
    const FILE = '11111111-1111-1111-1111-111111111111';
    const FOLDER = '22222222-2222-2222-2222-222222222222';
    const ITEM = '33333333-3333-3333-3333-333333333333';
    const LINK = '99999999-9999-9999-9999-999999999999';
    const guest = {
      Id: 12,
      Title: 'Guest',
      Email: 'guest@fabrikam.com',
      LoginName: 'i:0#.f|membership|guest_fabrikam.com#ext#@contoso.onmicrosoft.com',
      PrincipalType: 1
    };

    it('returns external users and sharing links, widest first, with what they open', async () => {
      sharePoint
        .on('GET', /^web\/siteusers\?\$filter=substringof\('#ext#',LoginName\)\+or\+substringof\('urn:spo:guest',LoginName\)/i, [guest])
        .on('GET', /^web\/sitegroups\?\$select=Id,Title&\$filter=startswith\(Title,'SharingLinks\.'\)/i, [
          { Id: 20, Title: `SharingLinks.${FILE}.OrganizationView.${LINK}` },
          { Id: 21, Title: `SharingLinks.${FOLDER}.Flexible.${LINK}` },
          { Id: 22, Title: `SharingLinks.${ITEM.toUpperCase()}.AnonymousEdit.${LINK}` },
          { Id: 23, Title: 'Not a link' }
        ])
        .on('GET', /^web\/sitegroups\(21\)\/users/i, [guest])
        .on('GET', /^web\/sitegroups\(\d+\)\/users/i, [])
        .on('GET', new RegExp(`^web/getFileById\\('${FILE}'\\)`, 'i'), { Name: 'Plan.docx', ServerRelativeUrl: '/sites/hr/Shared Documents/Plan.docx' })
        .on('GET', /^web\/getFileById/i, { error: 'secret' }, 404)
        .on('GET', new RegExp(`^web/getFolderById\\('${FOLDER}'\\)`, 'i'), { Name: 'Offers', ServerRelativeUrl: '/sites/hr/Shared Documents/Offers' })
        .on('GET', /^web\/getFolderById/i, { error: 'secret' }, 404)
        .on('GET', 'web', { MembersCanShare: true });

      expect(await run('sp.site.getSharing')).toEqual({
        ok: true,
        data: {
          membersCanShare: true,
          externalUsers: [{ name: 'Guest', type: 'user', email: 'guest@fabrikam.com', external: true }],
          linkCounts: { anyone: 1, specificPeople: 1, organization: 1, other: 0 },
          links: [
            { scope: 'anyone', access: 'edit', itemId: ITEM },
            {
              scope: 'specificPeople',
              name: 'Offers',
              path: '/sites/hr/Shared Documents/Offers',
              people: [{ name: 'Guest', type: 'user', email: 'guest@fabrikam.com', external: true }]
            },
            { scope: 'organization', access: 'view', name: 'Plan.docx', path: '/sites/hr/Shared Documents/Plan.docx' }
          ],
          note: expect.any(String)
        }
      });
      expect(sharePoint.batches).toBe(2);
    });

    it('describes only as many links as asked for, and makes no further request when there are none', async () => {
      sharePoint
        .on('GET', 'web/siteUsers', [])
        .on('GET', /^web\/sitegroups\(\d+\)\/users/i, [])
        .on('GET', 'web/siteGroups', [
          { Id: 20, Title: `SharingLinks.${FILE}.OrganizationView.${LINK}` },
          { Id: 22, Title: `SharingLinks.${FILE}.AnonymousView.${LINK}` }
        ])
        .on('GET', /^web\/getFileById/i, { Name: 'Plan.docx', ServerRelativeUrl: '/sites/hr/Plan.docx' })
        .on('GET', 'web', { MembersCanShare: false });
      expect(await run('sp.site.getSharing', { top: 1 })).toMatchObject({
        data: {
          linkCounts: { anyone: 1, organization: 1 },
          links: [{ scope: 'anyone', access: 'view', name: 'Plan.docx' }],
          moreLinks: true
        }
      });

      sharePoint.override('GET', 'web/siteGroups', []);
      sharePoint.batches = 0;
      expect(await run('sp.site.getSharing')).toMatchObject({ data: { membersCanShare: false, links: [] } });
      expect(sharePoint.batches).toBe(0);
    });
  });

  it('keeps names and descriptions within the sizes agents handle well', () => {
    for (const tool of registry.list()) {
      expect(tool.name.length).toBeLessThanOrEqual(30);
      expect(tool.description.length).toBeLessThanOrEqual(500);
      for (const property of Object.values(tool.inputSchema.properties ?? {})) {
        expect((property as { description: string }).description.length).toBeLessThanOrEqual(150);
      }
    }
  });

  describe('sp.list.getSchema', () => {
    it('describes each editable column and how to set it', async () => {
      sharePoint
        .on('GET', /^web\/lists\/getByTitle\('Tasks'\)\/fields/i, [
          field('Title', 'Text', { Required: true, MaxLength: 255 }),
          field('Due', 'DateTime', { DisplayFormat: 0 }),
          field('Status', 'Choice', { Choices: ['Open', 'Done'], FillInChoice: false }),
          field('Owner', 'User'),
          field('Project', 'Lookup', { LookupList: '{44444444-4444-4444-4444-444444444444}' }),
          field('Total', 'Calculated')
        ])
        .on('GET', /^web\/lists\/getByTitle\('Tasks'\)/i, { Id: 'list-id', Title: 'Tasks', BaseType: 0, ItemCount: 42 });

      expect(await run('sp.list.getSchema', { list: 'Tasks' })).toEqual({
        ok: true,
        data: {
          id: 'list-id',
          title: 'Tasks',
          isLibrary: false,
          itemCount: 42,
          columns: [
            { name: 'Title', title: 'Title', type: 'Text', format: 'text', required: true, maxLength: 255 },
            { name: 'Due', title: 'Due', type: 'DateTime', format: 'date such as 2026-12-31' },
            { name: 'Status', title: 'Status', type: 'Choice', format: 'one of choices', choices: ['Open', 'Done'] },
            { name: 'Owner', title: 'Owner', type: 'User', format: 'user id or email address' },
            {
              name: 'Project',
              title: 'Project',
              type: 'Lookup',
              format: 'item id in lookupList',
              lookupList: '44444444-4444-4444-4444-444444444444'
            }
          ],
          readOnlyColumns: ['Id', 'Created', 'Modified', 'Author', 'Editor']
        }
      });
    });

    it('says when the list does not exist', async () => {
      sharePoint.on('GET', /^web\/lists/, { 'odata.error': {} }, 404);
      expect(await run('sp.list.getSchema', { list: 'Nope' })).toMatchObject({ error: { code: 'NOT_FOUND' } });
    });
  });

  describe('sp.user.resolve', () => {
    const person = (name: string, email: string, extra: object = {}): object => ({
      Key: `i:0#.f|membership|${email}`,
      DisplayText: name,
      EntityType: 'User',
      EntityData: { Email: email, ...extra }
    });

    it('finds people and gives the site id of those who have one', async () => {
      sharePoint
        .on('POST', /clientpeoplepickersearchuser/i, {
          ClientPeoplePickerSearchUser: JSON.stringify([
            person('Ada Lovelace', 'ada@contoso.com', { Title: 'Engineer', Department: 'R&D' }),
            person('Adam Smith', 'adam@contoso.com'),
            { Key: 'c:0o.c|federateddirectoryclaimprovider|1', DisplayText: 'Admins', EntityType: 'FormsRole' }
          ])
        })
        .on('GET', /^web\/siteUsers\(@v\).*\|ada@contoso\.com'$/i, { Id: 9 })
        .on('GET', /^web\/siteUsers\(@v\)/i, {}, 404);

      expect(await run('sp.user.resolve', { query: 'ada' })).toEqual({
        ok: true,
        data: {
          people: [
            { name: 'Ada Lovelace', email: 'ada@contoso.com', jobTitle: 'Engineer', department: 'R&D', id: 9 },
            { name: 'Adam Smith', email: 'adam@contoso.com', id: null }
          ],
          note: expect.stringContaining('email address')
        }
      });
      expect(sharePoint.sent('POST')[0].body).toMatchObject({
        queryParams: { QueryString: 'ada', MaximumEntitySuggestions: 5 }
      });
    });

    it('returns an empty list when nobody matches', async () => {
      sharePoint.on('POST', /clientpeoplepickersearchuser/i, { ClientPeoplePickerSearchUser: '[]' });
      expect(await run('sp.user.resolve', { query: 'zz' })).toEqual({ ok: true, data: { people: [] } });
    });
  });

  describe('sp.news.list', () => {

    const withTimeZone = (): void => {
      sharePoint.timeZone('(UTC-08:00) Pacific Time (US and Canada)', -8 * 60);
    };
    it('returns published news on this site, newest first, without drafts', async () => {
      withTimeZone();
      sharePoint.on('GET', /getList\('\/sites\/hr\/SitePages'\)\/items/i, [
        {
          Title: 'Holiday hours',
          Description: 'Offices close early.',
          FileRef: '/sites/hr/SitePages/Holiday-hours.aspx',
          FirstPublishedDate: '2026-12-10T09:00:00Z',
          Author: { Title: 'Ada Lovelace' }
        },
        { Title: 'Unpublished draft', Description: null, FileRef: '/sites/hr/SitePages/Draft.aspx', FirstPublishedDate: null }
      ]);

      expect(await run('sp.news.list', { top: 3 })).toEqual({
        ok: true,
        data: {
          scope: 'site',
          timeZone: '(UTC-08:00) Pacific Time (US and Canada)',
          posts: [
            {
              title: 'Holiday hours',
              url: `${WEB_URL}/SitePages/Holiday-hours.aspx`,
              description: 'Offices close early.',
              author: 'Ada Lovelace',
              published: '2026-12-10T01:00:00-08:00'
            }
          ]
        }
      });
      const query = new URLSearchParams(sharePoint.requests[0].url.split('?')[1]);
      expect(query.get('$filter')).toBe('PromotedState eq 2');
      expect(query.get('$orderby')).toBe('FirstPublishedDate desc');
    });

    it('handles time zones ahead of UTC with half-hour offsets', async () => {
      sharePoint
        .on('GET', /getList\('\/sites\/hr\/SitePages'\)\/items/i, [
          { Title: 'Diwali', FileRef: '/sites/hr/SitePages/Diwali.aspx', FirstPublishedDate: '2026-12-10T20:00:00Z' }
        ])
        .timeZone('(UTC+05:30) Chennai, Kolkata, Mumbai, New Delhi', 5 * 60 + 30);
      expect(await run('sp.news.list')).toMatchObject({
        data: { posts: [{ published: '2026-12-11T01:30:00+05:30' }] }
      });
    });

    it('searches every site in the hub', async () => {
      withTimeZone();
      sharePoint
        .on('GET', /^site\?/i, { HubSiteId: '55555555-5555-5555-5555-555555555555' })
        .on('POST', /search\/postquery/i, {
          PrimaryQueryResult: {
            RelevantResults: {
              TotalRows: 1,
              Table: {
                Rows: [
                  {
                    Cells: [
                      { Key: 'Title', Value: 'Q4 results' },
                      { Key: 'Path', Value: 'https://contoso.sharepoint.com/sites/finance/SitePages/Q4.aspx' },
                      { Key: 'Author', Value: 'Grace Hopper;Ada Lovelace' },
                      { Key: 'FirstPublishedDate', Value: '2026-12-11T08:00:00.0000000Z' },
                      { Key: 'SiteTitle', Value: 'Finance' }
                    ]
                  }
                ]
              }
            }
          }
        });

      expect(await run('sp.news.list', { scope: 'hub' })).toEqual({
        ok: true,
        data: {
          scope: 'hub',
          timeZone: '(UTC-08:00) Pacific Time (US and Canada)',
          posts: [
            {
              title: 'Q4 results',
              url: 'https://contoso.sharepoint.com/sites/finance/SitePages/Q4.aspx',
              description: '',
              author: 'Grace Hopper',
              published: '2026-12-11T00:00:00-08:00',
              site: 'Finance'
            }
          ]
        }
      });
      expect(JSON.stringify(sharePoint.sent('POST').find(({ url }) => /postquery/i.test(url))!.body)).toContain(
        'PromotedState:2 DepartmentId:{55555555-5555-5555-5555-555555555555}'
      );
    });

    it('explains when the site is not in a hub', async () => {
      sharePoint.on('GET', /^site\?/i, { HubSiteId: '00000000-0000-0000-0000-000000000000' });
      expect(await run('sp.news.list', { scope: 'hub' })).toMatchObject({
        error: { code: 'NOT_FOUND', message: expect.stringContaining('not part of a hub') }
      });
    });
  });
});
