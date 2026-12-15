import type { PageContext } from '@microsoft/sp-page-context';
import { spfi, SPFx, type ISPFXContext, type SPFI } from '@pnp/sp';
import '@pnp/sp/clientside-pages';
import '@pnp/sp/fields';
import '@pnp/sp/files';
import '@pnp/sp/folders';
import '@pnp/sp/items';
import '@pnp/sp/lists';
import '@pnp/sp/profiles';
import '@pnp/sp/regional-settings';
import '@pnp/sp/search';
import '@pnp/sp/security';
import '@pnp/sp/site-users';
import '@pnp/sp/sites';
import '@pnp/sp/webs';

/** The part of an SPFx component context the tools need. */
export interface SharePointContext {
  readonly pageContext: PageContext;
}

/**
 * Runs as the signed-in user through their browser session. Call it for every tool call rather than keeping
 * the result: SharePoint updates `pageContext` when the user navigates without a full page load.
 */
export function getSp(context: SharePointContext): SPFI {
  return spfi().using(SPFx(context as unknown as ISPFXContext));
}
