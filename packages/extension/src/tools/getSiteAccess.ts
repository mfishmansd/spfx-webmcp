import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { getList } from '../sharepoint/lists';
import { describePrincipal, isDirectoryGroup, type DescribedPrincipal, type Principal } from '../sharepoint/principals';
import { defineTool } from './defineTool';

interface Input {
  readonly list?: string;
}

interface Securable {
  readonly Title: string;
  readonly HasUniqueRoleAssignments: boolean;
}

interface RoleAssignment {
  readonly Member: Principal & { readonly Users?: readonly Principal[] };
  readonly RoleDefinitionBindings: readonly {
    readonly Name: string;
    readonly RoleTypeKind: number;
    readonly Hidden: boolean;
  }[];
}

interface ListInfo {
  readonly Id: string;
  readonly Title: string;
  readonly HasUniqueRoleAssignments: boolean;
}

/** SharePoint gives Limited Access by itself, such as to reach one shared file. It lets nobody open the site. */
const LIMITED_ACCESS = 1;
const MAX_ASSIGNMENTS = 500;
const MAX_ENTRIES = 50;
const MAX_MEMBERS = 25;
const MAX_LISTS = 200;
const PRINCIPAL_COLUMNS = ['Id', 'Title', 'Email', 'LoginName', 'PrincipalType'];

export function getSiteAccess(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.site.getAccess',
    title: 'Read who has access',
    description:
      'Returns who has access to the current site and with which permission levels: its administrators, groups with their members, people given access directly, and the lists that have their own permissions. Pass list for one list or library. The user must be allowed to see permissions, as site owners are.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        list: { type: 'string', minLength: 1, description: 'List title or id. Omit for the site.' }
      },
      additionalProperties: false
    },
    async execute({ list }) {
      const sp = await getSp(context);
      const assignmentsOf = (securable: {
        readonly roleAssignments: ReturnType<typeof getList>['roleAssignments'];
      }): Promise<RoleAssignment[]> =>
        securable.roleAssignments.expand('Member/Users', 'RoleDefinitionBindings').top(MAX_ASSIGNMENTS)<
          RoleAssignment[]
        >();

      if (list) {
        const target = getList(sp, list);
        const [info, assignments] = await Promise.all([
          target.select('Title', 'HasUniqueRoleAssignments')<Securable>(),
          assignmentsOf(target)
        ]);
        return {
          scope: { type: 'list', title: info.Title, inheritsFromSite: !info.HasUniqueRoleAssignments },
          ...describeAccess(assignments)
        };
      }

      const [info, assignments, admins, lists] = await Promise.all([
        sp.web.select('Title', 'HasUniqueRoleAssignments')<Securable>(),
        assignmentsOf(sp.web),
        sp.web.siteUsers.filter('IsSiteAdmin eq true').select(...PRINCIPAL_COLUMNS)<Principal[]>(),
        sp.web.lists
          .select('Id', 'Title', 'HasUniqueRoleAssignments')
          .filter('Hidden eq false')
          .top(MAX_LISTS)<ListInfo[]>()
      ]);
      return {
        scope: { type: 'site', title: info.Title, inheritsFromParentSite: !info.HasUniqueRoleAssignments },
        siteAdmins: admins.map(describePrincipal),
        ...describeAccess(assignments),
        listsWithOwnPermissions: lists
          .filter((entry) => entry.HasUniqueRoleAssignments)
          .map((entry) => ({ id: entry.Id, title: entry.Title }))
      };
    }
  });
}

interface AccessEntry extends DescribedPrincipal {
  readonly roles: string[];
  readonly members?: DescribedPrincipal[];
  readonly moreMembers?: true;
}

function describeAccess(assignments: readonly RoleAssignment[]): object {
  const entries: AccessEntry[] = [];
  let limitedAccessOnly = 0;
  for (const { Member, RoleDefinitionBindings } of assignments) {
    const roles = RoleDefinitionBindings.filter((role) => !role.Hidden && role.RoleTypeKind !== LIMITED_ACCESS).map(
      (role) => role.Name
    );
    if (roles.length === 0) {
      limitedAccessOnly++;
      continue;
    }
    const users = Member.Users;
    entries.push({
      ...describePrincipal(Member),
      roles,
      ...(users ? { members: users.slice(0, MAX_MEMBERS).map(describePrincipal) } : {}),
      ...(users && users.length > MAX_MEMBERS ? { moreMembers: true as const } : {})
    });
  }

  const shown = entries.slice(0, MAX_ENTRIES);
  const hasDirectoryGroup = shown.some(
    (entry) => isDirectoryGroup(entry.type) || entry.members?.some((member) => isDirectoryGroup(member.type))
  );
  const notes = [
    ...(hasDirectoryGroup
      ? ['Members of Microsoft 365 groups, security groups and distribution lists are kept in the directory and are not listed.']
      : []),
    ...(limitedAccessOnly > 0
      ? ['limitedAccessOnly counts users and sharing links that reach single files or items only. sp.site.getSharing lists the links.']
      : [])
  ];
  return {
    access: shown,
    ...(entries.length > MAX_ENTRIES || assignments.length >= MAX_ASSIGNMENTS ? { moreAccess: true } : {}),
    ...(limitedAccessOnly > 0 ? { limitedAccessOnly } : {}),
    ...(notes.length > 0 ? { note: notes.join(' ') } : {})
  };
}
