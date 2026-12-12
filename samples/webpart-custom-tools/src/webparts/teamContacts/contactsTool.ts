import type { ToolDefinition } from 'spfx-webmcp';
import { filterContacts, type Contact } from './contacts';

interface Input {
  readonly search?: string;
}

const MAX_RESULTS = 25;

/** The tool uses the same data function as the web part, so people and agents get the same answer. */
export function createContactsTool(loadContacts: () => Promise<Contact[]>): ToolDefinition<Input> {
  return {
    name: 'contacts.team.list',
    title: 'List team contacts',
    description: 'Returns the names and email addresses of people on the current SharePoint site.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        search: { type: 'string', maxLength: 100, description: 'Part of a name or email address.' }
      },
      additionalProperties: false
    },
    async execute({ search = '' }) {
      const matches = filterContacts(await loadContacts(), search);
      return { total: matches.length, contacts: matches.slice(0, MAX_RESULTS) };
    }
  };
}
