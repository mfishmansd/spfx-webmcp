import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import {
  ensurePeople,
  formatValue,
  getWritableFields,
  readTextValue,
  resolveValues,
  toRequestBody
} from '../sharepoint/fieldValues';
import { getList } from '../sharepoint/lists';
import { requireVersion } from '../sharepoint/version';
import { COLUMN_VALUES_SCHEMA, defineTool } from './defineTool';

interface Input {
  readonly list: string;
  readonly itemId: number;
  readonly values: Readonly<Record<string, unknown>>;
  /** Set by `prepare`, never by the agent: the item version the user saw in the dialog. */
  readonly etag?: string;
}

interface ListInfo {
  readonly Id: string;
  readonly Title: string;
  readonly DefaultDisplayFormUrl: string;
}

export function updateListItem(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.list.updateItem',
    title: 'Update list item',
    description:
      'Changes columns of one item in a list or library in the current site. The user is asked to confirm and sees the old and new values. Get column names and allowed values from sp.list.getSchema.',
    access: 'write',
    inputSchema: {
      type: 'object',
      properties: {
        list: { type: 'string', minLength: 1, description: 'List title or id.' },
        itemId: { type: 'integer', minimum: 1, description: 'Id of the item to change.' },
        values: COLUMN_VALUES_SCHEMA
      },
      required: ['list', 'itemId', 'values'],
      additionalProperties: false
    },
    async prepare(input) {
      const list = getList(await getSp(context), input.list);
      const [info, fields] = await Promise.all([list.select('Id', 'Title')<ListInfo>(), getWritableFields(list)]);
      const values = resolveValues(fields, input.values);
      const item = list.items.getById(input.itemId);
      // The version is read before the values, so a change in between is refused rather than overwritten.
      const etag = requireVersion((await item.select('Id')<Record<string, unknown>>())['odata.etag']);
      const current = await item.fieldValuesAsText<Record<string, string>>();
      const name = readTextValue(current, 'Title') || readTextValue(current, 'FileLeafRef') || `Item ${input.itemId}`;

      return {
        // The list id and version are fixed now, so the change goes to exactly what the user confirmed.
        input: {
          list: info.Id,
          itemId: input.itemId,
          values: input.values,
          etag
        },
        summary: `Update ${values.length === 1 ? 'a column' : `${values.length} columns`} of "${name}" in "${info.Title}"`,
        details: [
          { label: 'Site', value: context.pageContext.web.absoluteUrl },
          { label: 'Item', value: `${name} (id ${input.itemId})` },
          ...values.map(({ field, value }) => ({
            label: field.Title,
            value: `${formatValue(readTextValue(current, field.InternalName))} → ${formatValue(value)}`
          }))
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
      // With the version from the dialog, SharePoint refuses the change if someone edited the item meanwhile.
      await list.items.getById(input.itemId).update(toRequestBody(values), requireVersion(input.etag));

      const url = new URL(info.DefaultDisplayFormUrl, context.pageContext.web.absoluteUrl);
      url.searchParams.set('ID', String(input.itemId));
      return {
        id: input.itemId,
        list: info.Title,
        url: url.href,
        updated: values.map(({ field }) => field.InternalName)
      };
    }
  });
}
