/*
 * Everything the tools use from PnPjs at run time. It is most of the extension's code, so `client.ts` loads it as
 * a separate file when a tool first runs. Elsewhere, import only types from PnPjs.
 */
import '@pnp/sp/batching';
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
import '@pnp/sp/site-groups';
import '@pnp/sp/site-users';
import '@pnp/sp/sites';
import '@pnp/sp/webs';

export { PrincipalSource, PrincipalType, spfi, SPFx, SPQueryable } from '@pnp/sp';
export { PermissionKind } from '@pnp/sp/security';
