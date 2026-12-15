import { ToolError, type ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import {
  assertRequiredValues,
  ensurePeople,
  formatValue,
  getWritableFields,
  resolveValues,
  toRequestBody
} from '../sharepoint/fieldValues';
import { getList } from '../sharepoint/lists';
import { COLUMN_VALUES_SCHEMA, defineTool } from './defineTool';

interface Input {
  readonly list: string;
  readonly values: Readonly<Record<string, unknown>>;
}

interface ListInfo {
  readonly Id: string;
  readonly Title: string;
  readonly BaseType: number;
  readonly DefaultDisplayFormUrl: string;
}

const GENERIC_LIST = 0;

export function addListItem(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.list.addItem',
    title: 'Add list item',
    description:
      'Adds one item to a SharePoint list in the current site. The user is asked to confirm. Does not upload files to libraries. Get column names and allowed values from sp.list.getSchema.',
    access: 'write',
    inputSchema: {
      type: 'object',
      properties: {
        list: { type: 'string', minLength: 1, description: 'List title or id.' },
        values: COLUMN_VALUES_SCHEMA
      },
      required: ['list', 'values'],
      additionalProperties: false
    },
    async prepare(input) {
      const list = getList(await getSp(context), input.list);
      const [info, fields] = await Promise.all([
        list.select('Id', 'Title', 'BaseType')<ListInfo>(),
        getWritableFields(list)
      ]);
      if (info.BaseType !== GENERIC_LIST) {
        throw new ToolError('INVALID_INPUT', `"${info.Title}" is a library. This tool only adds items to lists.`);
      }
      const values = resolveValues(fields, input.values);
      assertRequiredValues(fields, values);
      return {
        input: { list: info.Id, values: input.values },
        summary: `Add an item to the list "${info.Title}"`,
        details: [
          { label: 'Site', value: context.pageContext.web.absoluteUrl },
          ...values.map(({ field, value }) => ({ label: field.Title, value: formatValue(value) }))
        ]
      };
    },
    async execute(input) {
      const sp = await getSp(context);
      const list = getList(sp, input.list);
      const [info, fields] = await Promise.all([
        list.select('Title', 'DefaultDisplayFormUrl')<ListInfo>(),
        getWritableFields(list)
      ]);
      const values = await ensurePeople(sp, resolveValues(fields, input.values));
      const item = await list.items.add(toRequestBody(values));
      const url = new URL(info.DefaultDisplayFormUrl, context.pageContext.web.absoluteUrl);
      url.searchParams.set('ID', String(item.Id));
      return { id: item.Id as number, list: info.Title, url: url.href };
    }
  });
}
