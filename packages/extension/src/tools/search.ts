import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { clip, normalizeWhitespace } from '../sharepoint/text';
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
      // The trailing slash keeps /sites/hr from also matching /sites/hr-archive.
      const siteUrl = context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      const results = await getSp(context).search({
        Querytext: scope === 'site' ? `(${query}) path:"${siteUrl}/"` : query,
        RowLimit: top,
        StartRow: startRow,
        SelectProperties: ['Title', 'Path', 'HitHighlightedSummary', 'Author', 'LastModifiedTime', 'FileType'],
        TrimDuplicates: true
      });
      const rows = results.PrimarySearchResults as readonly Row[];
      return {
        totalResults: results.TotalRows,
        results: rows.map((row) => ({
          title: row.Title ?? '',
          url: row.Path ?? '',
          summary: cleanSummary(row.HitHighlightedSummary ?? ''),
          author: row.Author ?? '',
          modified: row.LastModifiedTime ?? '',
          fileType: row.FileType ?? ''
        })),
        ...(startRow + rows.length < results.TotalRows && rows.length > 0 ? { nextStartRow: startRow + rows.length } : {})
      };
    }
  });
}
