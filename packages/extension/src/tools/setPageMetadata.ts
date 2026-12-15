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
import { getPageItem, getPagesLibrary, resolvePagePath, toAbsoluteUrl } from '../sharepoint/page';
import { requireVersion } from '../sharepoint/version';
import { COLUMN_VALUES_SCHEMA, defineTool, PAGE_PATH_SCHEMA } from './defineTool';

interface Input {
  readonly pagePath?: string;
  readonly values: Readonly<Record<string, unknown>>;
  /** Set by `prepare`, never by the agent: the page version the user saw in the dialog. */
  readonly etag?: string;
}

export function setPageMetadata(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.page.setMetadata',
    title: 'Update page metadata',
    description:
      'Changes the title, description or other columns of a site page. The user is asked to confirm. The page is not published. Get column names from sp.page.getMetadata.',
    access: 'write',
    inputSchema: {
      type: 'object',
      properties: { pagePath: PAGE_PATH_SCHEMA, values: COLUMN_VALUES_SCHEMA },
      required: ['values'],
      additionalProperties: false
    },
    async prepare(input) {
      const sp = await getSp(context);
      // Fixed now, so navigating away while the dialog is open cannot redirect the change to another page.
      const pagePath = await resolvePagePath(context, sp, input.pagePath);
      const values = resolveValues(await getWritableFields(getPagesLibrary(context, sp)), input.values);
      // The version is read before the values, so a change in between is refused rather than overwritten.
      const { item, etag } = await getPageItem(context, sp, pagePath);
      const version = requireVersion(etag);
      const current = await item.fieldValuesAsText<Record<string, string>>();

      return {
        input: { pagePath, values: input.values, etag: version },
        summary: `Update ${values.length === 1 ? 'a property' : `${values.length} properties`} of this page`,
        details: [
          { label: 'Page', value: pagePath },
          ...values.map(({ field, value }) => ({
            label: field.Title,
            value: `${formatValue(readTextValue(current, field.InternalName))} → ${formatValue(value)}`
          }))
        ]
      };
    },
    async execute(input) {
      const sp = await getSp(context);
      const pagePath = await resolvePagePath(context, sp, input.pagePath);
      const values = resolveValues(await getWritableFields(getPagesLibrary(context, sp)), input.values);
      const { item } = await getPageItem(context, sp, pagePath);
      // With the version from the dialog, SharePoint refuses the change if someone edited the page meanwhile.
      await item.update(toRequestBody(await ensurePeople(sp, values)), requireVersion(input.etag));

      return {
        pagePath,
        url: toAbsoluteUrl(context, pagePath),
        updated: values.map(({ field }) => field.InternalName)
      };
    }
  });
}
