import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { getWritableFields, type Field } from '../sharepoint/fieldValues';
import { getList } from '../sharepoint/lists';
import { defineTool } from './defineTool';

interface Input {
  readonly list: string;
}

interface ListInfo {
  readonly Id: string;
  readonly Title: string;
  readonly BaseType: number;
  readonly ItemCount: number;
}

const LIBRARY = 1;

/** Columns every list has. They can be read and filtered, but not set. */
const READ_ONLY_COLUMNS = ['Id', 'Created', 'Modified', 'Author', 'Editor'];

/** What a value must look like when an agent sets the column. */
const FORMATS: Readonly<Record<string, string>> = {
  Text: 'text',
  Note: 'text',
  Choice: 'one of choices',
  MultiChoice: 'list of choices',
  Number: 'number',
  Currency: 'number',
  Boolean: 'true or false',
  URL: 'link, or { url, description }',
  User: 'user id or email address',
  UserMulti: 'list of user ids or email addresses',
  Lookup: 'item id in lookupList',
  LookupMulti: 'list of item ids in lookupList'
};

function describe(field: Field): object {
  const dateOnly = field.TypeAsString === 'DateTime' && field.DisplayFormat === 0;
  return {
    name: field.InternalName,
    title: field.Title,
    type: field.TypeAsString,
    format:
      field.TypeAsString === 'DateTime'
        ? dateOnly
          ? 'date such as 2026-12-31'
          : 'date and time with a time zone, such as 2026-12-31T09:00:00Z'
        : FORMATS[field.TypeAsString],
    ...(field.Required ? { required: true } : {}),
    ...(field.Choices ? { choices: field.Choices } : {}),
    ...(field.Choices && field.FillInChoice ? { otherChoicesAllowed: true } : {}),
    ...(field.TypeAsString.startsWith('Text') && field.MaxLength ? { maxLength: field.MaxLength } : {}),
    ...(field.TypeAsString.startsWith('Lookup') && field.LookupList
      ? { lookupList: field.LookupList.replace(/[{}]/g, '') }
      : {})
  };
}

export function getListSchema(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.list.getSchema',
    title: 'Read list columns',
    description:
      'Returns the columns of a list or library in the current site: internal names, types, required columns, allowed choices and the value format each one takes. Use it before sp.list.query, sp.list.addItem or sp.list.updateItem.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: { list: { type: 'string', minLength: 1, description: 'List title or id.' } },
      required: ['list'],
      additionalProperties: false
    },
    async execute(input) {
      const list = getList(await getSp(context), input.list);
      const [info, fields] = await Promise.all([
        list.select('Id', 'Title', 'BaseType', 'ItemCount')<ListInfo>(),
        getWritableFields(list)
      ]);
      return {
        id: info.Id,
        title: info.Title,
        isLibrary: info.BaseType === LIBRARY,
        itemCount: info.ItemCount,
        columns: fields.map(describe),
        readOnlyColumns: READ_ONLY_COLUMNS
      };
    }
  });
}
