import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, loadPnp, type SharePointContext } from '../sharepoint/client';
import { findCurrentPagePath, getPageItem, toAbsoluteUrl } from '../sharepoint/page';
import { canvasToText } from '../sharepoint/text';
import { defineTool } from './defineTool';

interface Input {
  readonly offset?: number;
  readonly maxChars?: number;
}

interface PageData {
  readonly Title: string;
  readonly Description?: string;
  readonly CanvasContent1?: string;
}

export const DEFAULT_PAGE_TEXT_LENGTH = 1500;

export function getCurrentPage(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.page.getCurrent',
    title: 'Read current page',
    description:
      'Returns the title, URL, description and text of the SharePoint page the user is viewing. Long text comes in parts: pass nextOffset as offset to continue.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        offset: { type: 'integer', minimum: 0, description: 'Character position to start from. Default 0.' },
        maxChars: {
          type: 'integer',
          minimum: 100,
          maximum: 10000,
          description: `Most characters of text to return. Default ${DEFAULT_PAGE_TEXT_LENGTH}.`
        }
      },
      additionalProperties: false
    },
    async execute({ offset = 0, maxChars = DEFAULT_PAGE_TEXT_LENGTH }) {
      const { SPQueryable } = await loadPnp();
      const sp = await getSp(context);
      const { web, list } = context.pageContext;
      const site = { title: web.title, url: web.absoluteUrl };
      const pagePath = await findCurrentPagePath(context, sp);

      if (!pagePath) {
        return {
          isSitePage: false,
          title: document.title,
          url: window.location.origin + window.location.pathname,
          site,
          ...(list ? { list: { id: list.id.toString(), title: list.title } } : {})
        };
      }

      const { id } = await getPageItem(context, sp, pagePath);
      const page = await SPQueryable([sp.web, context.pageContext.web.absoluteUrl], `_api/sitepages/pages(${id})`)<PageData>();
      const text = canvasToText(page.CanvasContent1);
      const end = offset + maxChars;

      return {
        isSitePage: true,
        title: page.Title,
        url: toAbsoluteUrl(context, pagePath),
        pagePath,
        description: page.Description ?? '',
        site,
        text: text.slice(offset, end),
        totalChars: text.length,
        ...(end < text.length ? { nextOffset: end } : {})
      };
    }
  });
}
