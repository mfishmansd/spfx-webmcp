import type { SPFI } from '@pnp/sp';
import type { IList } from '@pnp/sp/lists';
import { ToolError } from 'spfx-webmcp';

export interface Field {
  readonly InternalName: string;
  readonly EntityPropertyName: string;
  readonly Title: string;
  readonly TypeAsString: string;
  readonly Required: boolean;
  readonly DefaultValue?: string;
  readonly Choices?: readonly string[];
  readonly FillInChoice?: boolean;
  readonly MaxLength?: number;
  /** For DateTime columns: 0 is date only. */
  readonly DisplayFormat?: number;
  /** For Lookup columns: the id of the list it looks up. */
  readonly LookupList?: string;
}

const WRITABLE_TYPES: ReadonlySet<string> = new Set([
  'Text',
  'Note',
  'Choice',
  'MultiChoice',
  'Number',
  'Currency',
  'Boolean',
  'DateTime',
  'URL',
  'User',
  'UserMulti',
  'Lookup',
  'LookupMulti'
]);

/** Columns that hold a page's structure. Changing them as plain values can break the page. */
const PAGE_STRUCTURE_FIELDS: ReadonlySet<string> = new Set([
  'CanvasContent1',
  'LayoutWebpartsContent',
  'BannerImageUrl',
  'PageLayoutType',
  'PromotedState',
  'FirstPublishedDate'
]);

export async function getWritableFields(list: IList): Promise<Field[]> {
  // No $select: type-specific properties such as Choices do not exist on every column.
  const fields = await list.fields.filter('Hidden eq false and ReadOnlyField eq false')<Field[]>();
  return fields.filter(
    (field) => WRITABLE_TYPES.has(field.TypeAsString) && !PAGE_STRUCTURE_FIELDS.has(field.InternalName)
  );
}

function findField(fields: readonly Field[], name: string): Field {
  const exact = fields.find((field) => field.InternalName === name);
  if (exact) {
    return exact;
  }
  const matches = fields.filter((field) => field.Title.toLowerCase() === name.toLowerCase());
  if (matches.length === 1) {
    return matches[0];
  }
  throw new ToolError(
    'INVALID_INPUT',
    matches.length > 1
      ? `Several columns are called "${name}". Use one of the internal names: ${matches.map((field) => field.InternalName).join(', ')}.`
      : `There is no editable column called "${name}". Editable columns: ${fields.map((field) => field.InternalName).join(', ')}.`
  );
}

export interface ResolvedValue {
  readonly field: Field;
  readonly value: unknown;
}

/** Matches column names and checks every value, so that a change is either fully valid or not sent at all. */
export function resolveValues(fields: readonly Field[], values: Readonly<Record<string, unknown>>): ResolvedValue[] {
  const resolved = Object.entries(values).map(([name, value]) => ({ field: findField(fields, name), value }));
  const names = resolved.map(({ field }) => field.InternalName);
  const duplicate = names.find((name, index) => names.indexOf(name) !== index);
  if (duplicate) {
    throw new ToolError('INVALID_INPUT', `The column "${duplicate}" was given more than once.`);
  }
  toRequestBody(resolved);
  return resolved;
}

/** Builds the REST body for creating or updating an item. */
export function toRequestBody(values: readonly ResolvedValue[]): Record<string, unknown> {
  const entries = values.map(({ field, value }) => {
    const isReference = /^(User|Lookup)/.test(field.TypeAsString);
    return [isReference ? `${field.EntityPropertyName}Id` : field.EntityPropertyName, convert(field, value)] as const;
  });
  return Object.fromEntries(entries);
}

function convert(field: Field, value: unknown): unknown {
  if (value === null) {
    if (field.Required) {
      throw invalid(field, 'is required and cannot be cleared');
    }
    return null;
  }

  switch (field.TypeAsString) {
    case 'Text':
    case 'Note':
      if (typeof value !== 'string') {
        throw invalid(field, 'needs text');
      }
      if (field.MaxLength && value.length > field.MaxLength) {
        throw invalid(field, `allows at most ${field.MaxLength} characters`);
      }
      return value;
    case 'Choice':
      return checkChoice(field, value);
    case 'MultiChoice':
      if (!Array.isArray(value)) {
        throw invalid(field, 'needs a list of choices');
      }
      return value.map((choice) => checkChoice(field, choice));
    case 'Number':
    case 'Currency':
      if (typeof value !== 'number') {
        throw invalid(field, 'needs a number');
      }
      return value;
    case 'Boolean':
      if (typeof value !== 'boolean') {
        throw invalid(field, 'needs true or false');
      }
      return value;
    case 'DateTime':
      return convertDate(field, value);
    case 'URL':
      return convertUrl(field, value);
    case 'User':
      return checkPerson(field, value);
    case 'Lookup':
      return checkId(field, value);
    case 'UserMulti':
      if (!Array.isArray(value)) {
        throw invalid(field, 'needs a list of user ids or email addresses');
      }
      return value.map((person) => checkPerson(field, person));
    case 'LookupMulti':
      if (!Array.isArray(value)) {
        throw invalid(field, 'needs a list of numeric ids');
      }
      return value.map((id) => checkId(field, id));
    default:
      throw invalid(field, `has the type ${field.TypeAsString}, which is not supported`);
  }
}

function checkChoice(field: Field, value: unknown): string {
  if (typeof value !== 'string') {
    throw invalid(field, 'needs text');
  }
  if (!field.FillInChoice && field.Choices && !field.Choices.includes(value)) {
    throw invalid(field, `allows only: ${field.Choices.join(', ')}`);
  }
  return value;
}

function checkId(field: Field, value: unknown): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1) {
    throw invalid(field, 'needs a numeric id');
  }
  return value;
}

const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const CLAIMS_PATTERN = /^i:0#\.f\|membership\|[^\s@]+@[^\s@]+$/i;

/** A person is a site user id, or an email or login that `ensurePeople` turns into one after confirmation. */
function checkPerson(field: Field, value: unknown): number | string {
  if (typeof value === 'string' && (EMAIL_PATTERN.test(value) || CLAIMS_PATTERN.test(value))) {
    return value;
  }
  if (typeof value === 'number' && Number.isInteger(value) && value > 0) {
    return value;
  }
  throw invalid(field, 'needs a user id or an email address. sp.user.resolve finds both');
}

/**
 * Replaces email addresses in people columns with site user ids. SharePoint adds a person to the site's user list
 * the first time they are used, as its own people picker does, so call this only after the user has confirmed.
 */
export async function ensurePeople(sp: SPFI, values: readonly ResolvedValue[]): Promise<ResolvedValue[]> {
  const ids = new Map<string, Promise<number>>();
  const toId = (person: unknown): unknown => {
    if (typeof person !== 'string') {
      return person;
    }
    let id = ids.get(person.toLowerCase());
    if (!id) {
      id = sp.web.ensureUser(person).then(
        (user: { Id: number }) => user.Id,
        () => {
          throw new ToolError('NOT_FOUND', `SharePoint could not find a person with the address "${person}".`);
        }
      );
      ids.set(person.toLowerCase(), id);
    }
    return id;
  };

  return Promise.all(
    values.map(async ({ field, value }) => {
      if (!field.TypeAsString.startsWith('User') || value === null) {
        return { field, value };
      }
      return { field, value: Array.isArray(value) ? await Promise.all(value.map(toId)) : await toId(value) };
    })
  );
}

function convertDate(field: Field, value: unknown): string {
  if (typeof value === 'string') {
    if (field.DisplayFormat === 0 && /^\d{4}-\d{2}-\d{2}$/.test(value) && isValidDate(value)) {
      // Noon UTC falls on the same calendar day in nearly every site time zone; midnight does not.
      return `${value}T12:00:00Z`;
    }
    if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:\d{2})$/.test(value) && isValidDate(value)) {
      return new Date(value).toISOString();
    }
  }
  throw invalid(
    field,
    field.DisplayFormat === 0
      ? 'needs a date such as 2026-12-31'
      : 'needs a date and time with a time zone, such as 2026-12-31T09:00:00Z'
  );
}

function isValidDate(value: string): boolean {
  const day = value.slice(0, 10);
  const parsed = new Date(`${day}T00:00:00Z`);
  // JavaScript rolls 2026-02-30 over to March instead of rejecting it.
  return !isNaN(Date.parse(value)) && !isNaN(parsed.getTime()) && parsed.toISOString().startsWith(day);
}

function convertUrl(field: Field, value: unknown): { Url: string; Description: string } {
  const { url, description } =
    typeof value === 'string'
      ? { url: value, description: undefined }
      : (value as { url?: unknown; description?: unknown });
  if (typeof url !== 'string' || !/^https?:\/\//i.test(url)) {
    throw invalid(field, 'needs a link that starts with http:// or https://');
  }
  return { Url: url, Description: typeof description === 'string' ? description : url };
}

function invalid(field: Field, problem: string): ToolError {
  return new ToolError('INVALID_INPUT', `The column "${field.InternalName}" ${problem}.`);
}

export function assertRequiredValues(fields: readonly Field[], values: readonly ResolvedValue[]): void {
  const provided = new Set(values.map(({ field }) => field.InternalName));
  const missing = fields.filter(
    (field) => field.Required && !field.DefaultValue && !provided.has(field.InternalName)
  );
  if (missing.length > 0) {
    throw new ToolError(
      'INVALID_INPUT',
      `These columns are required: ${missing.map((field) => field.InternalName).join(', ')}.`
    );
  }
}

export function formatValue(value: unknown): string {
  if (value === null || value === undefined || value === '') {
    return '(empty)';
  }
  return typeof value === 'string' ? value : JSON.stringify(value);
}

/** Reads a column from `FieldValuesAsText`, where SharePoint encodes underscores in the names. */
export function readTextValue(values: Readonly<Record<string, string>>, internalName: string): string {
  const encoded = internalName.replace(/_/g, '_x005f_');
  return values[internalName] ?? values[encoded] ?? values[`OData_${encoded}`] ?? '';
}
