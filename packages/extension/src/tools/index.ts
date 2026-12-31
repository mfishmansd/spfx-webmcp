import type { ToolDefinition } from 'spfx-webmcp';
import type { SharePointContext } from '../sharepoint/client';
import { addListItem } from './addListItem';
import { checkPermission } from './checkPermission';
import { createPageFromTemplate } from './createPageFromTemplate';
import { getCurrentPage } from './getCurrentPage';
import { getListSchema } from './getListSchema';
import { getPageMetadata } from './getPageMetadata';
import { getSiteAccess } from './getSiteAccess';
import { getSiteInfo } from './getSiteInfo';
import { getSiteSharing } from './getSiteSharing';
import { listNews } from './listNews';
import { queryList } from './queryList';
import { resolveUser } from './resolveUser';
import { search } from './search';
import { setPageMetadata } from './setPageMetadata';
import { updateListItem } from './updateListItem';

// Each tool has its own input type. The registry validates input before a tool sees it.
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type AnyTool = ToolDefinition<any>;

export function createStandardTools(context: SharePointContext): AnyTool[] {
  return [
    getCurrentPage(context),
    getPageMetadata(context),
    search(context),
    queryList(context),
    getListSchema(context),
    checkPermission(context),
    resolveUser(context),
    getSiteInfo(context),
    getSiteAccess(context),
    getSiteSharing(context),
    listNews(context),
    setPageMetadata(context),
    createPageFromTemplate(context),
    addListItem(context),
    updateListItem(context)
  ];
}
