import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { getWritableFields, readTextValue } from '../sharepoint/fieldValues';
import { getPageItem, getPagesLibrary, resolvePagePath, toAbsoluteUrl } from '../sharepoint/page';
import { clip } from '../sharepoint/text';
import { toSiteTimes } from '../sharepoint/time';
import { defineTool, PAGE_PATH_SCHEMA } from './defineTool';

interface Input {
  readonly pagePath?: string;
}

interface PageItem {
  readonly Created: string;
  readonly Modified: string;
  readonly Author: { readonly Title: string };
  readonly Editor: { readonly Title: string };
}

interface PageFile {
  readonly MajorVersion: number;
  readonly MinorVersion: number;
}

const MAX_VALUE_LENGTH = 300;

export function getPageMetadata(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.page.getMetadata',
    title: 'Read page metadata',
    description:
      'Returns a site page\'s author, dates, version and editable columns with their types, values and allowed choices. Use it before sp.page.setMetadata.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: { pagePath: PAGE_PATH_SCHEMA },
      additionalProperties: false
    },
    async execute({ pagePath: requested }) {
      const sp = await getSp(context);
      const pagePath = await resolvePagePath(context, sp, requested);
      const { item } = await getPageItem(context, sp, pagePath);
      const [details, file, values, fields] = await Promise.all([
        item.select('Created', 'Modified', 'Author/Title', 'Editor/Title').expand('Author', 'Editor')<PageItem>(),
        sp.web.getFileByServerRelativePath(pagePath).select('MajorVersion', 'MinorVersion')<PageFile>(),
        item.fieldValuesAsText<Record<string, string>>(),
        getWritableFields(getPagesLibrary(context, sp))
      ]);
      const {
        timeZone,
        times: [created, modified]
      } = await toSiteTimes(sp, [details.Created, details.Modified]);

      return {
        pagePath,
        url: toAbsoluteUrl(context, pagePath),
        createdBy: details.Author.Title,
        created,
        modifiedBy: details.Editor.Title,
        modified,
        timeZone,
        version: `${file.MajorVersion}.${file.MinorVersion}`,
        isDraft: file.MinorVersion > 0,
        columns: fields.map((field) => ({
          name: field.InternalName,
          title: field.Title,
          type: field.TypeAsString,
          value: clip(readTextValue(values, field.InternalName), MAX_VALUE_LENGTH),
          ...(field.Required ? { required: true } : {}),
          ...(field.Choices ? { choices: field.Choices } : {})
        }))
      };
    }
  });
}
