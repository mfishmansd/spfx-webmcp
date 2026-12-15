import type { SPFI } from '@pnp/sp';
import { ToolError, type ToolDefinition } from 'spfx-webmcp';
import { getSp, type SharePointContext } from '../sharepoint/client';
import { isNotFound } from '../sharepoint/errors';
import { fileExists, getWebPath, toAbsoluteUrl } from '../sharepoint/page';
import { defineTool } from './defineTool';

interface Input {
  readonly template: string;
  readonly title: string;
  readonly fileName?: string;
}

interface TemplateFile {
  readonly Name: string;
  readonly Title?: string;
  readonly ServerRelativeUrl: string;
}

const MAX_LISTED_TEMPLATES = 20;

async function getTemplates(context: SharePointContext, sp: SPFI): Promise<TemplateFile[]> {
  try {
    return await sp.web
      .getFolderByServerRelativePath(`${getWebPath(context)}/SitePages/Templates`)
      .files.select('Name', 'Title', 'ServerRelativeUrl')<TemplateFile[]>();
  } catch (error) {
    // The folder only exists once somebody has saved a page template.
    if (isNotFound(error)) {
      return [];
    }
    throw error;
  }
}

async function findTemplate(context: SharePointContext, sp: SPFI, name: string): Promise<TemplateFile> {
  const templates = await getTemplates(context, sp);
  const wanted = name.toLowerCase();
  const matches = templates.filter(
    ({ Name, Title }) =>
      Name.toLowerCase() === wanted ||
      Name.toLowerCase() === `${wanted}.aspx` ||
      Title?.toLowerCase() === wanted
  );
  if (matches.length === 1) {
    return matches[0];
  }
  const listed = (matches.length > 1 ? matches : templates).slice(0, MAX_LISTED_TEMPLATES).map(({ Name }) => Name);
  throw new ToolError(
    matches.length > 1 ? 'INVALID_INPUT' : 'NOT_FOUND',
    matches.length > 1
      ? `Several templates are called "${name}". Use a file name: ${listed.join(', ')}.`
      : `There is no page template called "${name}". ${
          listed.length > 0 ? `Templates: ${listed.join(', ')}.` : 'This site has no page templates.'
        }`
  );
}

function toFileName(input: Input): string {
  const base = (input.fileName ?? input.title)
    .replace(/\.aspx$/i, '')
    .replace(/["*:<>?/\\|#%&{}~]/g, '')
    .trim()
    .replace(/\s+/g, '-')
    .replace(/^[.-]+|[.-]+$/g, '')
    .slice(0, 100);
  if (!base) {
    throw new ToolError('INVALID_INPUT', 'Provide a fileName that contains letters or numbers.');
  }
  return `${base}.aspx`;
}

async function assertAvailable(sp: SPFI, pagePath: string): Promise<void> {
  if (await fileExists(sp, pagePath)) {
    throw new ToolError('CONFLICT', `A page already exists at ${pagePath}. Choose another fileName.`);
  }
}

export function createPageFromTemplate(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.page.createFromTemplate',
    title: 'Create page from template',
    description:
      'Creates a draft site page from one of the site\'s page templates. The user is asked to confirm. The page is not published.',
    access: 'write',
    inputSchema: {
      type: 'object',
      properties: {
        template: { type: 'string', minLength: 1, description: 'Title or file name of a page template in this site.' },
        title: { type: 'string', minLength: 1, maxLength: 255, description: 'Title of the new page.' },
        fileName: { type: 'string', minLength: 1, maxLength: 100, description: 'Optional. Derived from the title.' }
      },
      required: ['template', 'title'],
      additionalProperties: false
    },
    async prepare(input) {
      const sp = await getSp(context);
      const template = await findTemplate(context, sp, input.template);
      const fileName = toFileName(input);
      const pagePath = `${getWebPath(context)}/SitePages/${fileName}`;
      await assertAvailable(sp, pagePath);
      return {
        input: { template: template.Name, title: input.title, fileName },
        summary: 'Create a draft page from a template',
        details: [
          { label: 'Title', value: input.title },
          { label: 'Template', value: template.Title || template.Name },
          { label: 'Address', value: pagePath }
        ]
      };
    },
    async execute(input) {
      const sp = await getSp(context);
      const template = await findTemplate(context, sp, input.template);
      const fileName = toFileName(input);
      await assertAvailable(sp, `${getWebPath(context)}/SitePages/${fileName}`);

      const source = await sp.web.loadClientsidePage(template.ServerRelativeUrl);
      const page = await source.copy(sp.web, fileName, input.title, false);

      // SharePoint picks the final name, so report what it chose.
      const { FileRef } = await page.getItem<{ FileRef: string }>('FileRef');
      return { pagePath: FileRef, url: toAbsoluteUrl(context, FileRef), title: input.title, isDraft: true };
    }
  });
}
