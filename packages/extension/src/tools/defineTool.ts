import type { ToolDefinition } from 'spfx-webmcp';
import { toToolError } from '../sharepoint/errors';

async function guard<T>(run: () => T | Promise<T>): Promise<T> {
  try {
    return await run();
  } catch (error) {
    throw toToolError(error);
  }
}

/** Adds SharePoint error handling to a tool. */
export function defineTool<TInput>(tool: ToolDefinition<TInput>): ToolDefinition<TInput> {
  const { prepare, execute } = tool;
  return {
    ...tool,
    ...(prepare ? { prepare: (input, context) => guard(() => prepare(input, context)) } : {}),
    execute: (input, context) => guard(() => execute(input, context))
  };
}

export const PAGE_PATH_SCHEMA = {
  type: 'string',
  description: 'Server-relative path, e.g. /sites/hr/SitePages/Home.aspx. Omit for the page the user is viewing.'
};

/** Column values for write tools. Types are checked against the list's columns. */
export const COLUMN_VALUES_SCHEMA = {
  type: 'object',
  minProperties: 1,
  maxProperties: 50,
  description: 'Column names and values. Dates are ISO 8601. People are user ids or email addresses, lookups numeric ids. null clears a value.'
};
