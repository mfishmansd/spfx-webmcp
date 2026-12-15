import type { SPFI } from '@pnp/sp';
import type { IItem } from '@pnp/sp/items';
import type { IList } from '@pnp/sp/lists';
import { ToolError } from 'spfx-webmcp';
import type { SharePointContext } from './client';
import { isNotFound } from './errors';

/** `SitePages/Forms` holds the library's own views, which are not pages. */
const SITE_PAGE_PATTERN = /\/SitePages\/(?!Forms\/).+\.aspx$/i;

export function getWebPath(context: SharePointContext): string {
  return context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
}

/**
 * Server-relative path of the site page in the address bar, or `undefined` on any other kind of page.
 * Reads the address rather than `pageContext.listItem`, which can lag behind after in-page navigation.
 */
export async function findCurrentPagePath(context: SharePointContext, sp: SPFI): Promise<string | undefined> {
  const path = decodeURIComponent(window.location.pathname);
  if (SITE_PAGE_PATTERN.test(path)) {
    return path;
  }
  const webPath = getWebPath(context);
  if (path.replace(/\/$/, '').toLowerCase() !== webPath.toLowerCase()) {
    return undefined;
  }
  const { WelcomePage } = await sp.web.rootFolder.select('WelcomePage')<{ WelcomePage: string }>();
  const homePath = `${webPath}/${WelcomePage}`;
  return SITE_PAGE_PATTERN.test(homePath) ? homePath : undefined;
}

/** Resolves the page a tool should act on: the one the agent named, or the one the user is looking at. */
export async function resolvePagePath(
  context: SharePointContext,
  sp: SPFI,
  requested: string | undefined
): Promise<string> {
  if (requested === undefined) {
    const current = await findCurrentPagePath(context, sp);
    if (!current) {
      throw new ToolError('NOT_FOUND', 'The user is not on a site page. Provide pagePath.');
    }
    return current;
  }

  const prefix = `${getWebPath(context)}/SitePages/`.toLowerCase();
  if (
    !requested.toLowerCase().startsWith(prefix) ||
    !SITE_PAGE_PATTERN.test(requested) ||
    requested.split('/').includes('..')
  ) {
    throw new ToolError(
      'INVALID_INPUT',
      `pagePath must be the server-relative path of a page in this site, such as "${getWebPath(context)}/SitePages/Home.aspx".`
    );
  }
  return requested;
}

/** The library's title depends on the site language, but its address is always the same. */
export function getPagesLibrary(context: SharePointContext, sp: SPFI): IList {
  return sp.web.getList(`${getWebPath(context)}/SitePages`);
}

/**
 * Addresses the item by library and id. PnPjs's `file.getItem()` derives the address from response metadata
 * and falls back to the site itself when it cannot, which is not safe for an update.
 */
export async function getPageItem(
  context: SharePointContext,
  sp: SPFI,
  pagePath: string
): Promise<{ readonly id: number; readonly item: IItem; readonly etag: string | undefined }> {
  const entity = await sp.web
    .getFileByServerRelativePath(pagePath)
    .listItemAllFields.select('Id')<{ readonly Id: number; readonly 'odata.etag'?: string }>();
  return {
    id: entity.Id,
    item: getPagesLibrary(context, sp).items.getById(entity.Id),
    etag: entity['odata.etag']
  };
}

/** Unlike PnPjs's `exists()`, this does not treat a failed request as a missing file. */
export async function fileExists(sp: SPFI, path: string): Promise<boolean> {
  try {
    const { Exists } = await sp.web.getFileByServerRelativePath(path).select('Exists')<{ Exists: boolean }>();
    return Exists;
  } catch (error) {
    if (isNotFound(error)) {
      return false;
    }
    throw error;
  }
}

export function toAbsoluteUrl(context: SharePointContext, serverRelativePath: string): string {
  const path = serverRelativePath.split('/').map(encodeURIComponent).join('/');
  return new URL(path, context.pageContext.web.absoluteUrl).href;
}
