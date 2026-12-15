import { ToolError, type ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { clip, normalizeWhitespace } from '../sharepoint/text';
import { toSiteTimes } from '../sharepoint/time';
import { defineTool } from './defineTool';

interface Input {
  readonly query: string;
  readonly scope?: 'site' | 'tenant';
  readonly top?: number;
  readonly startRow?: number;
}

interface Row {
  readonly Title?: string;
  readonly Path?: string;
  readonly HitHighlightedSummary?: string;
  readonly Author?: string;
  readonly LastModifiedTime?: string;
  readonly FileType?: string;
}

const DEFAULT_TOP = 5;
const MAX_SUMMARY_LENGTH = 200;

/** Search marks matches with tags such as `<c0>` and gaps with `<ddd/>`. */
function cleanSummary(summary: string): string {
  return clip(normalizeWhitespace(summary.replace(/<ddd\s*\/>/g, '… ').replace(/<\/?c\d+>/g, '')), MAX_SUMMARY_LENGTH);
}

/**
 * Site scope wraps the query in parentheses before adding the site filter. Its own parentheses must therefore nest,
 * or a query such as `a) OR (b` would close the group early and search the whole tenant. KQL cannot escape them,
 * so such queries are refused. Parentheses inside a quoted phrase are text and do not count.
 */
function nestsCorrectly(query: string): boolean {
  let depth = 0;
  let quoted = false;
  for (const character of query) {
    if (character === '"') {
      quoted = !quoted;
    } else if (!quoted && character === '(') {
      depth++;
    } else if (!quoted && character === ')' && --depth < 0) {
      return false;
    }
  }
  return depth === 0 && !quoted;
}

export function search(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.search.query',
    title: 'Search SharePoint',
    description:
      'Searches SharePoint with keywords or KQL, e.g. budget filetype:xlsx. Returns titles, URLs and summaries the current user can access.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', minLength: 1, maxLength: 1000, description: 'Keywords or a KQL query.' },
        scope: { type: 'string', enum: ['site', 'tenant'], description: 'Where to search. Default tenant.' },
        top: { type: 'integer', minimum: 1, maximum: 25, description: `Most results to return. Default ${DEFAULT_TOP}.` },
        startRow: { type: 'integer', minimum: 0, maximum: 500, description: 'Results to skip, for paging. Default 0.' }
      },
      required: ['query'],
      additionalProperties: false
    },
    async execute({ query, scope = 'tenant', top = DEFAULT_TOP, startRow = 0 }) {
      if (scope === 'site' && !nestsCorrectly(query)) {
        throw new ToolError(
          'INVALID_INPUT',
          'With scope "site", every parenthesis and quotation mark in the query must be closed, in order.'
        );
      }
      // The trailing slash keeps /sites/hr from also matching /sites/hr-archive.
      const siteUrl = context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      const sp = await getSp(context);
      const results = await sp.search({
        Querytext: scope === 'site' ? `(${query}) path:"${siteUrl}/"` : query,
        RowLimit: top,
        StartRow: startRow,
        SelectProperties: ['Title', 'Path', 'HitHighlightedSummary', 'Author', 'LastModifiedTime', 'FileType'],
        TrimDuplicates: true
      });
      const rows = results.PrimarySearchResults as readonly Row[];
      const { timeZone, times } =
        rows.length > 0 ? await toSiteTimes(sp, rows.map((row) => row.LastModifiedTime)) : { timeZone: undefined, times: [] };
      return {
        totalResults: results.TotalRows,
        ...(timeZone ? { timeZone } : {}),
        results: rows.map((row, index) => ({
          title: row.Title ?? '',
          url: row.Path ?? '',
          summary: cleanSummary(row.HitHighlightedSummary ?? ''),
          author: row.Author ?? '',
          modified: times[index],
          fileType: row.FileType ?? ''
        })),
        ...(startRow + rows.length < results.TotalRows && rows.length > 0 ? { nextStartRow: startRow + rows.length } : {})
      };
    }
  });
}
