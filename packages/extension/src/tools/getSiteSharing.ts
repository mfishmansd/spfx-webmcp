import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { isNotFound } from '../sharepoint/errors';
import {
  describePrincipal,
  EXTERNAL_USER_FILTER,
  type DescribedPrincipal,
  type Principal
} from '../sharepoint/principals';
import { defineTool } from './defineTool';

interface Input {
  readonly top?: number;
}

interface LinkGroup {
  readonly Id: number;
  readonly Title: string;
}

interface SharedItem {
  readonly Name: string;
  readonly ServerRelativeUrl: string;
}

type LinkScope = 'anyone' | 'specificPeople' | 'organization' | 'other';

interface SharingLink {
  readonly groupId: number;
  readonly itemId: string;
  readonly scope: LinkScope;
  readonly access?: string;
}

const DEFAULT_TOP = 20;
const MAX_LINK_GROUPS = 2000;
const MAX_EXTERNAL_USERS = 50;
const MAX_PEOPLE = 10;
const PRINCIPAL_COLUMNS = ['Id', 'Title', 'Email', 'LoginName', 'PrincipalType'];
/** The links that reach furthest come first, so that they are the ones shown when there are many. */
const SCOPE_ORDER: readonly LinkScope[] = ['anyone', 'specificPeople', 'organization', 'other'];

/**
 * SharePoint keeps a hidden group for every sharing link, named
 * `SharingLinks.<file or folder id>.<kind>.<link id>`, with kinds such as `AnonymousView`, `OrganizationEdit`
 * and `Flexible` for links to specific people.
 */
function parseLink(group: LinkGroup): SharingLink | undefined {
  const [, itemId, kind] = /^SharingLinks\.([0-9a-f-]{36})\.([A-Za-z]+)\./i.exec(group.Title) ?? [];
  if (!itemId) {
    return undefined;
  }
  const [, audience, access] = /^(Anonymous|Organization)(.*)$/.exec(kind) ?? [];
  return {
    groupId: group.Id,
    itemId: itemId.toLowerCase(),
    scope: audience === 'Anonymous' ? 'anyone' : audience ? 'organization' : kind === 'Flexible' ? 'specificPeople' : 'other',
    ...(access ? { access: access.toLowerCase() } : {})
  };
}

/** Gives `undefined` for what SharePoint cannot find, so that one missing file does not fail the whole call. */
function orMissing<T>(request: Promise<T>): Promise<T | undefined> {
  return request.catch((error: unknown) => {
    if (isNotFound(error)) {
      return undefined;
    }
    throw error;
  });
}

export function getSiteSharing(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.site.getSharing',
    title: 'Read sharing',
    description:
      'Returns how the current site is shared: its external users, how many sharing links there are for anyone, for the organization and for specific people, and the files and folders those links open, widest first. It shows what the current user may see, so site owners get the full picture.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        top: { type: 'integer', minimum: 1, maximum: 50, description: `Most links to describe. Default ${DEFAULT_TOP}.` }
      },
      additionalProperties: false
    },
    async execute({ top = DEFAULT_TOP }) {
      const sp = await getSp(context);
      const [web, externalUsers, groups] = await Promise.all([
        sp.web.select('MembersCanShare')<{ MembersCanShare: boolean }>(),
        sp.web.siteUsers
          .filter(EXTERNAL_USER_FILTER)
          .select(...PRINCIPAL_COLUMNS)
          .top(MAX_EXTERNAL_USERS + 1)<Principal[]>(),
        sp.web.siteGroups
          .select('Id', 'Title')
          .filter("startswith(Title,'SharingLinks.')")
          .top(MAX_LINK_GROUPS)<LinkGroup[]>()
      ]);

      const links = groups
        .map(parseLink)
        .filter((link): link is SharingLink => link !== undefined)
        .sort((a, b) => SCOPE_ORDER.indexOf(a.scope) - SCOPE_ORDER.indexOf(b.scope));
      const linkCounts = Object.fromEntries(
        SCOPE_ORDER.map((scope) => [scope, links.filter((link) => link.scope === scope).length])
      );
      const shown = links.slice(0, top);
      const { items, people } = shown.length > 0 ? await describeLinks(sp, shown) : { items: new Map(), people: [] };

      return {
        membersCanShare: web.MembersCanShare,
        externalUsers: externalUsers.slice(0, MAX_EXTERNAL_USERS).map(describePrincipal),
        ...(externalUsers.length > MAX_EXTERNAL_USERS ? { moreExternalUsers: true } : {}),
        linkCounts,
        links: shown.map((link, index) => {
          const item = items.get(link.itemId);
          const users: readonly Principal[] = people[index];
          return {
            scope: link.scope,
            ...(link.access ? { access: link.access } : {}),
            ...(item ? { name: item.Name, path: item.ServerRelativeUrl } : { itemId: link.itemId }),
            ...(users.length > 0 ? { people: users.slice(0, MAX_PEOPLE).map(describePrincipal) } : {}),
            ...(users.length > MAX_PEOPLE ? { morePeople: true } : {})
          };
        }),
        ...(links.length > shown.length || groups.length >= MAX_LINK_GROUPS ? { moreLinks: true } : {}),
        note: 'externalUsers are guests who were given access here at some time and may have lost it since. people are those a link was sent to or who have used it. A link with itemId instead of a name opens a list item, or something the user cannot see.'
      };
    }
  });
}

type Sp = Awaited<ReturnType<typeof getSp>>;

/** Finds what each link opens and who uses it, in one batched request, and a second one for folders. */
async function describeLinks(
  sp: Sp,
  links: readonly SharingLink[]
): Promise<{ items: Map<string, SharedItem>; people: Principal[][] }> {
  const itemIds = [...new Set(links.map((link) => link.itemId))];
  const [batched, execute] = sp.batched();
  const files = itemIds.map((id) =>
    orMissing(batched.web.getFileById(id).select('Name', 'ServerRelativeUrl')<SharedItem>())
  );
  const users = links.map((link) =>
    orMissing(
      batched.web.siteGroups
        .getById(link.groupId)
        .users.select(...PRINCIPAL_COLUMNS)
        .top(MAX_PEOPLE + 1)<Principal[]>()
    )
  );
  await execute();
  const found = await Promise.all(files);
  const people = (await Promise.all(users)).map((entry) => entry ?? []);

  const items = new Map<string, SharedItem>();
  itemIds.forEach((id, index) => {
    const file = found[index];
    if (file) {
      items.set(id, file);
    }
  });

  const unresolved = itemIds.filter((id) => !items.has(id));
  if (unresolved.length > 0) {
    const [folderBatch, executeFolders] = sp.batched();
    const folders = unresolved.map((id) =>
      orMissing(folderBatch.web.getFolderById(id).select('Name', 'ServerRelativeUrl')<SharedItem>())
    );
    await executeFolders();
    (await Promise.all(folders)).forEach((folder, index) => {
      if (folder) {
        items.set(unresolved[index], folder);
      }
    });
  }
  return { items, people };
}
