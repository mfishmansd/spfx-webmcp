import { PermissionKind } from '@pnp/sp/security';
import { ToolError, type ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { getList } from '../sharepoint/lists';
import { getPageItem, resolvePagePath } from '../sharepoint/page';
import { defineTool, PAGE_PATH_SCHEMA } from './defineTool';

const PERMISSIONS = {
  view: PermissionKind.ViewListItems,
  add: PermissionKind.AddListItems,
  edit: PermissionKind.EditListItems,
  delete: PermissionKind.DeleteListItems,
  approve: PermissionKind.ApproveItems,
  manageLists: PermissionKind.ManageLists,
  managePermissions: PermissionKind.ManagePermissions,
  manageSite: PermissionKind.ManageWeb
} as const;

interface Input {
  readonly permission: keyof typeof PERMISSIONS;
  readonly target: 'site' | 'list' | 'item' | 'page';
  readonly list?: string;
  readonly itemId?: number;
  readonly pagePath?: string;
}

export function checkPermission(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.user.checkPermission',
    title: 'Check permission',
    description:
      'Checks whether the current user may do something on the current site, a list, a list item or a site page.',
    access: 'read',
    untrustedContent: false,
    inputSchema: {
      type: 'object',
      properties: {
        permission: { type: 'string', enum: Object.keys(PERMISSIONS), description: 'What the user wants to do.' },
        target: { type: 'string', enum: ['site', 'list', 'item', 'page'], description: 'What to check it on.' },
        list: { type: 'string', minLength: 1, description: 'List title or id. Needed for list and item.' },
        itemId: { type: 'integer', minimum: 1, description: 'Item id. Needed for item.' },
        pagePath: PAGE_PATH_SCHEMA
      },
      required: ['permission', 'target'],
      additionalProperties: false
    },
    async execute({ permission, target, list, itemId, pagePath }) {
      const kind = PERMISSIONS[permission];
      const sp = getSp(context);
      const answer = (allowed: boolean): object => ({ permission, target, allowed });

      switch (target) {
        case 'site':
          return answer(await sp.web.currentUserHasPermissions(kind));
        case 'page': {
          const { item } = await getPageItem(context, sp, await resolvePagePath(context, sp, pagePath));
          return answer(await item.currentUserHasPermissions(kind));
        }
        case 'list':
        case 'item': {
          if (!list || (target === 'item' && !itemId)) {
            throw new ToolError('INVALID_INPUT', `Provide ${target === 'item' ? 'list and itemId' : 'list'}.`);
          }
          const securable = target === 'item' ? getList(sp, list).items.getById(itemId!) : getList(sp, list);
          return answer(await securable.currentUserHasPermissions(kind));
        }
      }
    }
  });
}
