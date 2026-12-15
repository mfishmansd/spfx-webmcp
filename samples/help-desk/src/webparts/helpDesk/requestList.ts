import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import { ToolError, type ToolErrorCode } from 'spfx-webmcp';
import { PRIORITIES, STATUSES, type HelpRequest, type NewRequest, type Priority, type RequestChanges, type Status } from './requests';

/** Where requests are kept. An interface so that tests do not need SharePoint. */
export interface RequestStore {
  /** Returns `undefined` when the demo has not been set up on this site. */
  load(): Promise<HelpRequest[] | undefined>;
  get(id: number): Promise<HelpRequest>;
  add(request: NewRequest): Promise<HelpRequest>;
  /** Fails with `CONFLICT` unless the request is still at this version. */
  update(id: number, changes: RequestChanges, version: string | undefined): Promise<HelpRequest>;
  /** Creates the list if needed. Safe to repeat after a failure. */
  setUp(samples: readonly NewRequest[]): Promise<void>;
  /** Moves every request to the recycle bin and adds the samples again. */
  reset(samples: readonly NewRequest[]): Promise<void>;
}

const LIST_TITLE = 'Help Desk Demo';
/** Shows that a list belongs to this demo, so that setup and reset never touch somebody else's. */
const LIST_DESCRIPTION = 'Made-up requests for the spfx-webmcp help desk demo. Safe to delete.';
const MAX_REQUESTS = 500;

const choiceField = (name: string, title: string, choices: readonly string[]): string =>
  `<Field Type="Choice" Name="${name}" StaticName="${name}" DisplayName="${title}" Format="Dropdown"><CHOICES>${choices
    .map((choice) => `<CHOICE>${choice}</CHOICE>`)
    .join('')}</CHOICES></Field>`;

const simpleField = (type: string, name: string, title: string, attributes: string = ''): string =>
  `<Field Type="${type}" Name="${name}" StaticName="${name}" DisplayName="${title}" ${attributes}/>`;

const FIELDS: Readonly<Record<string, string>> = {
  HdDetails: simpleField('Note', 'HdDetails', 'Details', 'NumLines="6" RichText="FALSE" '),
  HdLocation: simpleField('Text', 'HdLocation', 'Location', 'MaxLength="255" '),
  HdPriority: choiceField('HdPriority', 'Priority', PRIORITIES),
  HdStatus: choiceField('HdStatus', 'Status', STATUSES),
  HdAssignee: simpleField('Text', 'HdAssignee', 'Assigned to', 'MaxLength="255" '),
  HdReported: simpleField('DateTime', 'HdReported', 'Reported', 'Format="DateTime" '),
  HdResolved: simpleField('DateTime', 'HdResolved', 'Resolved', 'Format="DateTime" ')
};

/** AddFieldInternalNameHint + AddFieldToDefaultView. */
const FIELD_OPTIONS = 8 + 16;

const SELECT = `$select=Id,Title,${Object.keys(FIELDS).join(',')}`;

// eslint-disable-next-line @rushstack/no-new-null -- SharePoint returns null for empty columns.
type Nullable<T> = T | null;

interface ListItem {
  readonly '@odata.etag'?: string;
  readonly Id: number;
  readonly Title: Nullable<string>;
  readonly HdDetails: Nullable<string>;
  readonly HdLocation: Nullable<string>;
  readonly HdPriority: Nullable<Priority>;
  readonly HdStatus: Nullable<Status>;
  readonly HdAssignee: Nullable<string>;
  readonly HdReported: Nullable<string>;
  readonly HdResolved: Nullable<string>;
}

const toRequest = (item: ListItem): HelpRequest => ({
  id: item.Id,
  title: item.Title ?? '',
  details: item.HdDetails ?? '',
  location: item.HdLocation ?? '',
  priority: item.HdPriority ?? 'Normal',
  status: item.HdStatus ?? 'New',
  assignee: item.HdAssignee ?? '',
  reportedOn: item.HdReported ?? '',
  ...(item.HdResolved ? { resolvedOn: item.HdResolved } : {}),
  ...(item['@odata.etag'] ? { version: item['@odata.etag'] } : {})
});

const toItem = (request: NewRequest): Omit<ListItem, 'Id' | '@odata.etag'> => ({
  Title: request.title,
  HdDetails: request.details,
  HdLocation: request.location,
  HdPriority: request.priority,
  HdStatus: request.status,
  HdAssignee: request.assignee,
  HdReported: request.reportedOn,
  HdResolved: request.resolvedOn ?? null
});

const CONFLICT_MESSAGE = 'The request may have changed in the meantime. Refresh the board and try again.';

// These messages can reach an agent, so they never include SharePoint's response.
const STATUS_ERRORS: Readonly<Record<number, readonly [ToolErrorCode, string]>> = {
  401: ['PERMISSION_DENIED', 'You are not signed in or do not have access.'],
  403: ['PERMISSION_DENIED', 'You do not have permission to do this on this site.'],
  404: ['NOT_FOUND', 'That request does not exist.'],
  412: ['CONFLICT', CONFLICT_MESSAGE],
  429: ['THROTTLED', 'SharePoint is limiting requests. Wait before trying again.'],
  503: ['THROTTLED', 'SharePoint is busy. Wait before trying again.']
};

export class SharePointRequestStore implements RequestStore {
  private readonly _webApi: string;
  private readonly _listApi: string;

  public constructor(
    private readonly _client: SPHttpClient,
    webUrl: string
  ) {
    this._webApi = `${webUrl.replace(/\/$/, '')}/_api/web`;
    this._listApi = `${this._webApi}/lists/getbytitle('${encodeURIComponent(LIST_TITLE)}')`;
  }

  public async load(): Promise<HelpRequest[] | undefined> {
    const response = await this._fetch(`${this._listApi}/items?${SELECT}&$orderby=Id desc&$top=${MAX_REQUESTS}`);
    if (response.status === 404) {
      return undefined;
    }
    const { value } = await this._json<{ value: ListItem[] }>(response);
    return value.map(toRequest);
  }

  public async get(id: number): Promise<HelpRequest> {
    return toRequest(await this._json<ListItem>(await this._fetch(`${this._listApi}/items(${id})?${SELECT}`)));
  }

  public async add(request: NewRequest): Promise<HelpRequest> {
    const added = await this._json<ListItem>(await this._post(`${this._listApi}/items`, toItem(request)));
    const version = added['@odata.etag'];
    return { ...request, id: added.Id, ...(version ? { version } : {}) };
  }

  public async update(
    id: number,
    { status, priority, assignee }: RequestChanges,
    version: string | undefined
  ): Promise<HelpRequest> {
    if (!version) {
      throw new ToolError('CONFLICT', CONFLICT_MESSAGE);
    }
    const item: Partial<Record<keyof ListItem, Nullable<string>>> = {
      ...(priority === undefined ? {} : { HdPriority: priority }),
      ...(assignee === undefined ? {} : { HdAssignee: assignee }),
      ...(status === undefined
        ? {}
        : { HdStatus: status, HdResolved: status === 'Done' ? new Date().toISOString() : null })
    };
    this._check(
      await this._post(`${this._listApi}/items(${id})`, item, { 'X-HTTP-Method': 'MERGE', 'If-Match': version })
    );
    return this.get(id);
  }

  public async setUp(samples: readonly NewRequest[]): Promise<void> {
    const response = await this._fetch(`${this._listApi}?$select=Description,ItemCount`);
    let isEmpty = true;
    if (response.status === 404) {
      this._check(
        await this._post(`${this._webApi}/lists`, { Title: LIST_TITLE, Description: LIST_DESCRIPTION, BaseTemplate: 100 })
      );
    } else {
      const list = await this._json<{ Description: string; ItemCount: number }>(response);
      this._assertOwnList(list.Description);
      isEmpty = list.ItemCount === 0;
    }

    const { value } = await this._json<{ value: { InternalName: string }[] }>(
      await this._fetch(`${this._listApi}/fields?$select=InternalName`)
    );
    const existing = new Set(value.map((field) => field.InternalName));
    for (const [name, schema] of Object.entries(FIELDS)) {
      if (!existing.has(name)) {
        this._check(
          await this._post(`${this._listApi}/fields/createfieldasxml`, {
            parameters: {
              '@odata.type': '#SP.XmlSchemaFieldCreationInformation',
              SchemaXml: schema,
              Options: FIELD_OPTIONS
            }
          })
        );
      }
    }
    if (isEmpty) {
      await this._addAll(samples);
    }
  }

  public async reset(samples: readonly NewRequest[]): Promise<void> {
    const { Description } = await this._json<{ Description: string }>(
      await this._fetch(`${this._listApi}?$select=Description`)
    );
    this._assertOwnList(Description);
    for (const { id } of (await this.load()) ?? []) {
      this._check(await this._post(`${this._listApi}/items(${id})/recycle`));
    }
    await this._addAll(samples);
  }

  private async _addAll(requests: readonly NewRequest[]): Promise<void> {
    for (const request of requests) {
      await this.add(request);
    }
  }

  private _assertOwnList(description: string): void {
    if (description !== LIST_DESCRIPTION) {
      throw new ToolError('CONFLICT', `This site already has a different list called "${LIST_TITLE}".`);
    }
  }

  private _fetch(url: string): Promise<SPHttpClientResponse> {
    return this._client.get(url, SPHttpClient.configurations.v1);
  }

  private _post(url: string, body?: object, headers: Record<string, string> = {}): Promise<SPHttpClientResponse> {
    return this._client.post(url, SPHttpClient.configurations.v1, {
      headers,
      ...(body ? { body: JSON.stringify(body) } : {})
    });
  }

  private _check(response: SPHttpClientResponse): SPHttpClientResponse {
    if (!response.ok) {
      const [code, message] = STATUS_ERRORS[response.status] ?? ['INVALID_REQUEST', 'SharePoint rejected the request.'];
      throw new ToolError(code, message);
    }
    return response;
  }

  private async _json<T>(response: SPHttpClientResponse): Promise<T> {
    return (await this._check(response).json()) as T;
  }
}
