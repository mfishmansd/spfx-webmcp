import { SPHttpClient } from '@microsoft/sp-http';
import { ToolError } from 'spfx-webmcp';

export interface Contact {
  readonly name: string;
  readonly email: string;
}

interface SiteUser {
  readonly Title: string;
  readonly Email: string;
}

const PERSON = 1;

/** People SharePoint knows on this site: anyone who has visited it or been given access directly. */
export async function getContacts(client: SPHttpClient, webUrl: string): Promise<Contact[]> {
  const url = `${webUrl}/_api/web/siteusers?$select=Title,Email&$filter=PrincipalType eq ${PERSON}&$top=500`;
  const response = await client.get(url, SPHttpClient.configurations.v1);
  if (!response.ok) {
    // ToolError messages reach the agent. Anything else is reported as an unexpected failure.
    throw new ToolError(
      response.status === 403 ? 'PERMISSION_DENIED' : 'INVALID_REQUEST',
      'The contacts of this site could not be read.'
    );
  }
  const { value } = (await response.json()) as { value: SiteUser[] };
  return value
    .filter((user) => user.Email)
    .map((user) => ({ name: user.Title, email: user.Email }))
    .sort((a, b) => a.name.localeCompare(b.name));
}

export function filterContacts(contacts: readonly Contact[], search: string): Contact[] {
  const text = search.trim().toLowerCase();
  return contacts.filter(({ name, email }) => `${name} ${email}`.toLowerCase().includes(text));
}
