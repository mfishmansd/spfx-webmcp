import { SPHttpClient } from '@microsoft/sp-http';
import { ToolError, type ToolErrorCode } from 'spfx-webmcp';
import type { Column, ColumnType, DataProvider, Row, Rows, Source } from './data';

interface Field {
  readonly InternalName: string;
  readonly EntityPropertyName: string;
  readonly Title: string;
  readonly TypeAsString: string;
}

type ItemValue = string | number | boolean | { readonly Title?: string } | undefined;

const COLUMN_TYPES: Readonly<Record<string, ColumnType>> = {
  Text: 'text',
  Choice: 'text',
  Boolean: 'text',
  User: 'text',
  Lookup: 'text',
  Number: 'number',
  Currency: 'number',
  DateTime: 'date'
};
/** Columns whose value is another item, of which the title is read. */
const EXPANDED_TYPES: readonly string[] = ['User', 'Lookup'];
const SYSTEM_COLUMNS: readonly string[] = ['AppAuthor', 'AppEditor', 'ComplianceAssetId', 'FolderChildCount', 'ItemChildCount'];

const PAGE_SIZE = 1000;
const MAX_ROWS = 5000;

// These messages can reach an agent, so they never include SharePoint's response.
const STATUS_ERRORS: Readonly<Record<number, readonly [ToolErrorCode, string]>> = {
  401: ['PERMISSION_DENIED', 'You are not signed in or do not have access.'],
  403: ['PERMISSION_DENIED', 'You do not have permission to read this list.'],
  404: ['NOT_FOUND', 'That list does not exist, or you cannot see it.'],
  429: ['THROTTLED', 'SharePoint is limiting requests. Wait before trying again.'],
  503: ['THROTTLED', 'SharePoint is busy. Wait before trying again.']
};

/** Reads the lists of the current site as the current user. */
export class ListDataProvider implements DataProvider {
  private readonly _webApi: string;
  private readonly _fields = new Map<string, Promise<Field[]>>();

  public constructor(
    private readonly _client: SPHttpClient,
    webUrl: string
  ) {
    this._webApi = `${webUrl.replace(/\/$/, '')}/_api/web`;
  }

  public async getSources(): Promise<readonly Source[]> {
    const { value } = await this._get<{ value: { Id: string; Title: string; ItemCount: number }[] }>(
      `${this._webApi}/lists?$select=Id,Title,ItemCount&$filter=Hidden eq false and BaseType eq 0&$orderby=Title`
    );
    return value.filter((list) => list.ItemCount > 0).map((list) => ({ id: list.Id, title: list.Title }));
  }

  public async getColumns(sourceId: string): Promise<readonly Column[]> {
    return (await this._getFields(sourceId)).map((field) => ({
      name: field.InternalName,
      title: field.Title,
      type: COLUMN_TYPES[field.TypeAsString]
    }));
  }

  public async getRows(sourceId: string, columns: readonly Column[]): Promise<Rows> {
    const fields = (await this._getFields(sourceId)).filter((field) => columns.some(({ name }) => name === field.InternalName));
    const expanded = fields.filter((field) => EXPANDED_TYPES.includes(field.TypeAsString));
    const select = ['Id', ...fields.map((field) => (expanded.includes(field) ? `${field.EntityPropertyName}/Title` : field.EntityPropertyName))];

    const rows: Row[] = [];
    let url: string | undefined =
      `${this._webApi}/lists(guid'${sourceId}')/items?$select=${select.join(',')}&$top=${PAGE_SIZE}` +
      (expanded.length > 0 ? `&$expand=${expanded.map((field) => field.EntityPropertyName).join(',')}` : '');
    while (url && rows.length < MAX_ROWS) {
      const page: { value: Record<string, ItemValue>[]; '@odata.nextLink'?: string } = await this._get(url);
      rows.push(...page.value.map((item) => toRow(item, fields)));
      url = page['@odata.nextLink'];
    }
    return { rows, isComplete: !url };
  }

  private _getFields(listId: string): Promise<Field[]> {
    let fields = this._fields.get(listId);
    if (!fields) {
      fields = this._get<{ value: Field[] }>(
        `${this._webApi}/lists(guid'${listId}')/fields?$select=InternalName,EntityPropertyName,Title,TypeAsString&$filter=Hidden eq false`
      ).then(({ value }) =>
        value.filter(
          ({ InternalName, TypeAsString }) =>
            COLUMN_TYPES[TypeAsString] && !InternalName.startsWith('_') && !SYSTEM_COLUMNS.includes(InternalName)
        )
      );
      this._fields.set(listId, fields);
      // Try again next time.
      fields.catch(() => this._fields.delete(listId));
    }
    return fields;
  }

  private async _get<T>(url: string): Promise<T> {
    const response = await this._client.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const [code, message] = STATUS_ERRORS[response.status] ?? ['INVALID_REQUEST', 'SharePoint could not read this list.'];
      throw new ToolError(code, message);
    }
    return (await response.json()) as T;
  }
}

function toRow(item: Readonly<Record<string, ItemValue>>, fields: readonly Field[]): Row {
  const row: Record<string, string | number | undefined> = {};
  for (const { InternalName, EntityPropertyName } of fields) {
    // SharePoint returns null for empty columns.
    const value = item[EntityPropertyName] ?? undefined;
    if (typeof value === 'boolean') {
      row[InternalName] = value ? 'Yes' : 'No';
    } else {
      row[InternalName] = typeof value === 'object' ? value.Title : value;
    }
  }
  return row;
}
