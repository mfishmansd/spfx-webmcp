import { ToolError, type ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { getList } from '../sharepoint/lists';
import { clip } from '../sharepoint/text';
import { localizeTimes } from '../sharepoint/time';
import { defineTool } from './defineTool';

interface Input {
  readonly list: string;
  readonly fields?: readonly string[];
  readonly filter?: string;
  readonly orderBy?: string;
  readonly descending?: boolean;
  readonly top?: number;
  readonly afterId?: number;
}

const DEFAULT_FIELDS = ['Id', 'Title', 'Modified'];
const DEFAULT_TOP = 10;
const MAX_VALUE_LENGTH = 500;
const FIELD_PATTERN = '^[A-Za-z_][A-Za-z0-9_]*(/[A-Za-z_][A-Za-z0-9_]*)?$';

export function queryList(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.list.query',
    title: 'Query list items',
    description:
      'Returns items from a list or library in the current site. Use sp.site.getInfo to find lists and sp.list.getSchema for column names. Times are in the site\'s time zone, with their UTC offset. To page, pass the returned nextAfterId as afterId.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        list: { type: 'string', minLength: 1, description: 'List title or id.' },
        fields: {
          type: 'array',
          items: { type: 'string', pattern: FIELD_PATTERN },
          minItems: 1,
          maxItems: 20,
          description: 'Internal column names. Use Column/Title for people and lookups. Default Id, Title, Modified.'
        },
        filter: { type: 'string', minLength: 1, maxLength: 1000, description: "OData filter, e.g. Status eq 'Open'." },
        orderBy: { type: 'string', pattern: FIELD_PATTERN, description: 'Column to sort by. Default Id.' },
        descending: { type: 'boolean', description: 'Sort in descending order.' },
        top: { type: 'integer', minimum: 1, maximum: 50, description: `Most items to return. Default ${DEFAULT_TOP}.` },
        afterId: { type: 'integer', minimum: 0, description: 'Return items after this id. Not with orderBy.' }
      },
      required: ['list'],
      additionalProperties: false
    },
    async execute({ list, fields = DEFAULT_FIELDS, filter, orderBy, descending, top = DEFAULT_TOP, afterId }) {
      const sortsById = orderBy === undefined && !descending;
      if (afterId !== undefined && !sortsById) {
        throw new ToolError('INVALID_INPUT', 'afterId cannot be combined with orderBy or descending.');
      }

      const selected = Array.from(new Set(['Id', ...fields]));
      const expanded = Array.from(new Set(selected.filter((f) => f.includes('/')).map((f) => f.split('/')[0])));
      const filters = [afterId !== undefined ? `Id gt ${afterId}` : '', filter ? `(${filter})` : ''].filter(Boolean);

      const sp = await getSp(context);
      let query = getList(sp, list)
        .items.select(...selected)
        .orderBy(orderBy ?? 'Id', !descending)
        // One extra item shows whether there are more.
        .top(top + 1);
      if (expanded.length > 0) {
        query = query.expand(...expanded);
      }
      if (filters.length > 0) {
        query = query.filter(filters.join(' and '));
      }

      const rows = await query<Record<string, unknown>[]>();
      const { values: items, timeZone } = await localizeTimes(
        sp,
        rows.slice(0, top).map((row) => pick(row, selected))
      );
      const hasMore = rows.length > top;
      return {
        items,
        ...(timeZone ? { timeZone } : {}),
        hasMore,
        ...(hasMore && sortsById ? { nextAfterId: items[items.length - 1].Id } : {})
      };
    }
  });
}

/** Keeps the requested columns, without OData metadata, and shortens long text. */
function pick(row: Readonly<Record<string, unknown>>, fields: readonly string[]): Record<string, unknown> {
  const result: Record<string, unknown> = {};
  for (const field of fields) {
    const [name, property] = field.split('/');
    const value = property ? getProperty(row[name], property) : row[name];
    result[field] = typeof value === 'string' ? clip(value, MAX_VALUE_LENGTH) : (value ?? null);
  }
  return result;
}

function getProperty(value: unknown, property: string): unknown {
  if (Array.isArray(value)) {
    return value.map((entry) => getProperty(entry, property));
  }
  return (value as Record<string, unknown> | null | undefined)?.[property];
}
