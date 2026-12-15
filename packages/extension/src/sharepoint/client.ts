import type { PageContext } from '@microsoft/sp-page-context';
import type { ISPFXContext, SPFI } from '@pnp/sp';

/** The part of an SPFx component context the tools need. */
export interface SharePointContext {
  readonly pageContext: PageContext;
}

/** Loads PnPjs on first use, so that it does not weigh down every page. */
export function loadPnp(): Promise<typeof import('./pnp')> {
  return import(/* webpackChunkName: 'sharepoint-client' */ './pnp');
}

/**
 * Runs as the signed-in user through their browser session. Call it for every tool call rather than keeping
 * the result: SharePoint updates `pageContext` when the user navigates without a full page load.
 */
export async function getSp(context: SharePointContext): Promise<SPFI> {
  const { spfi, SPFx } = await loadPnp();
  return spfi().using(SPFx(context as unknown as ISPFXContext));
}
