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
import { COLUMN_VALUES_SCHEMA, defineTool, PAGE_PATH_SCHEMA } from './defineTool';

interface Input {
  readonly pagePath?: string;
  readonly values: Readonly<Record<string, unknown>>;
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
      const sp = getSp(context);
      // Fixed now, so navigating away while the dialog is open cannot redirect the change to another page.
      const pagePath = await resolvePagePath(context, sp, input.pagePath);
      const values = resolveValues(await getWritableFields(getPagesLibrary(context, sp)), input.values);
      const { item } = await getPageItem(context, sp, pagePath);
      const current = await item.fieldValuesAsText<Record<string, string>>();

      return {
        input: { pagePath, values: input.values },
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
      const sp = getSp(context);
      const pagePath = await resolvePagePath(context, sp, input.pagePath);
      const values = resolveValues(await getWritableFields(getPagesLibrary(context, sp)), input.values);
      const { item } = await getPageItem(context, sp, pagePath);
      await item.update(toRequestBody(await ensurePeople(sp, values)));

      return {
        pagePath,
        url: toAbsoluteUrl(context, pagePath),
        updated: values.map(({ field }) => field.InternalName)
      };
    }
  });
}
