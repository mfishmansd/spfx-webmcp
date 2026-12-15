import type { SPFI } from '@pnp/sp';
import { ToolError, type ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { getPagesLibrary, toAbsoluteUrl } from '../sharepoint/page';
import { clip } from '../sharepoint/text';
import { toIsoDate, toSiteTimes } from '../sharepoint/time';
import { defineTool } from './defineTool';

interface Input {
  readonly scope?: 'site' | 'hub';
  readonly top?: number;
}

/** SharePoint sends null for empty values, which the optional properties also cover. */
interface NewsItem {
  readonly Title?: string;
  readonly Description?: string;
  readonly FileRef: string;
  readonly FirstPublishedDate?: string;
  readonly Author?: { readonly Title?: string };
}

interface SearchRow {
  readonly Title?: string;
  readonly Path?: string;
  readonly Description?: string;
  readonly FirstPublishedDate?: string;
  readonly Author?: string;
  readonly SiteTitle?: string;
}

/** `PromotedState` 2 marks a page as a news post. */
const NEWS = 2;
const NO_HUB = '00000000-0000-0000-0000-000000000000';
const DEFAULT_TOP = 5;
const MAX_DESCRIPTION_LENGTH = 300;

export function listNews(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.news.list',
    title: 'List news',
    description:
      'Returns the latest published news posts on the current site, or on every site in its hub: title, link, description, author and publish date in the site\'s time zone, newest first.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        scope: {
          type: 'string',
          enum: ['site', 'hub'],
          description: 'site for this site only, hub for all sites in its hub. Default site.'
        },
        top: { type: 'integer', minimum: 1, maximum: 20, description: `Most posts to return. Default ${DEFAULT_TOP}.` }
      },
      additionalProperties: false
    },
    async execute({ scope = 'site', top = DEFAULT_TOP }) {
      const sp = await getSp(context);
      const posts = scope === 'site' ? await getSiteNews(context, sp, top) : await getHubNews(sp, top);
      if (posts.length === 0) {
        return { scope, posts };
      }
      const { timeZone, times } = await toSiteTimes(sp, posts.map((post) => post.published));
      return { scope, timeZone, posts: posts.map((post, index) => ({ ...post, published: times[index] })) };
    }
  });
}

interface Post {
  readonly title: string;
  readonly url: string;
  readonly description: string;
  readonly author: string;
  /** UTC until converted to the site's time zone. */
  readonly published: string;
  readonly site?: string;
}

async function getSiteNews(context: SharePointContext, sp: SPFI, top: number): Promise<Post[]> {
  const items = await getPagesLibrary(context, sp)
    .items.select('Title', 'Description', 'FileRef', 'FirstPublishedDate', 'Author/Title')
    .expand('Author')
    .filter(`PromotedState eq ${NEWS}`)
    .orderBy('FirstPublishedDate', false)
    // Drafts that were never published sort with them, so ask for more and drop those.
    .top(top * 2)<NewsItem[]>();
  return items
    .filter((item) => item.FirstPublishedDate)
    .slice(0, top)
    .map((item) => ({
      title: item.Title ?? '',
      url: toAbsoluteUrl(context, item.FileRef),
      description: clip(item.Description ?? '', MAX_DESCRIPTION_LENGTH),
      author: item.Author?.Title ?? '',
      published: toIsoDate(item.FirstPublishedDate)
    }));
}

async function getHubNews(sp: SPFI, top: number): Promise<Post[]> {
  const { HubSiteId } = await sp.site.select('HubSiteId')<{ HubSiteId?: string }>();
  if (!HubSiteId || HubSiteId === NO_HUB) {
    throw new ToolError('NOT_FOUND', 'This site is not part of a hub. Use scope "site".');
  }
  const results = await sp.search({
    Querytext: `PromotedState:${NEWS} DepartmentId:{${HubSiteId}}`,
    RowLimit: top,
    SelectProperties: ['Title', 'Path', 'Description', 'FirstPublishedDate', 'Author', 'SiteTitle'],
    SortList: [{ Property: 'FirstPublishedDate', Direction: 1 }],
    TrimDuplicates: false
  });
  const rows = results.PrimarySearchResults as readonly SearchRow[];
  return rows.map((row) => ({
    title: row.Title ?? '',
    url: row.Path ?? '',
    description: clip(row.Description ?? '', MAX_DESCRIPTION_LENGTH),
    // Search lists everyone who edited the post. The first is the one who created it, as in site scope.
    author: (row.Author ?? '').split(';')[0].trim(),
    published: toIsoDate(row.FirstPublishedDate),
    site: row.SiteTitle ?? ''
  }));
}
