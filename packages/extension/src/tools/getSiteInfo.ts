import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { clip } from '../sharepoint/text';
import { toSiteTimes } from '../sharepoint/time';
import { defineTool } from './defineTool';

interface WebInfo {
  readonly Title: string;
  readonly Description: string;
  readonly Url: string;
  readonly Created: string;
  readonly Language: number;
}

interface SiteInfo {
  readonly GroupId: string;
  readonly IsHubSite: boolean;
}

interface ListInfo {
  readonly Id: string;
  readonly Title: string;
  readonly BaseType: number;
  readonly ItemCount: number;
}

const DOCUMENT_LIBRARY = 1;
const MAX_LISTS = 50;
const EMPTY_GUID = '00000000-0000-0000-0000-000000000000';

export function getSiteInfo(context: SharePointContext): ToolDefinition<Record<string, never>> {
  return defineTool<Record<string, never>>({
    name: 'sp.site.getInfo',
    title: 'Read site information',
    description: 'Returns the current site\'s title, description, URL, time zone and its visible lists and libraries.',
    access: 'read',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    async execute() {
      const sp = await getSp(context);
      const [web, site, lists] = await Promise.all([
        sp.web.select('Title', 'Description', 'Url', 'Created', 'Language')<WebInfo>(),
        sp.site.select('GroupId', 'IsHubSite')<SiteInfo>(),
        sp.web.lists
          .select('Id', 'Title', 'BaseType', 'ItemCount')
          .filter('Hidden eq false')
          .top(MAX_LISTS + 1)<ListInfo[]>()
      ]);
      const {
        timeZone,
        times: [created]
      } = await toSiteTimes(sp, [web.Created]);
      return {
        title: web.Title,
        description: clip(web.Description, 300),
        url: web.Url,
        created,
        timeZone,
        language: web.Language,
        isHubSite: site.IsHubSite,
        isGroupConnected: Boolean(site.GroupId) && site.GroupId !== EMPTY_GUID,
        lists: lists.slice(0, MAX_LISTS).map((list) => ({
          id: list.Id,
          title: list.Title,
          type: list.BaseType === DOCUMENT_LIBRARY ? 'library' : 'list',
          itemCount: list.ItemCount
        })),
        ...(lists.length > MAX_LISTS ? { moreLists: true } : {})
      };
    }
  });
}
