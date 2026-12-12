import type { SPFI } from '@pnp/sp';
import type { IList } from '@pnp/sp/lists';

const GUID_PATTERN = /^\{?[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}\}?$/i;

export function getList(sp: SPFI, titleOrId: string): IList {
  return GUID_PATTERN.test(titleOrId)
    ? sp.web.lists.getById(titleOrId.replace(/[{}]/g, ''))
    : sp.web.lists.getByTitle(titleOrId);
}
