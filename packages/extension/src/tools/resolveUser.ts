import type { ToolDefinition } from 'spfx-webmcp';
import { getSp, loadPnp, type SharePointContext } from '../sharepoint/client';
import { isNotFound } from '../sharepoint/errors';
import { defineTool } from './defineTool';

interface Input {
  readonly query: string;
  readonly top?: number;
}

const DEFAULT_TOP = 5;

export function resolveUser(context: SharePointContext): ToolDefinition<Input> {
  return defineTool<Input>({
    name: 'sp.user.resolve',
    title: 'Find people',
    description:
      'Finds people in the organization by name or email address, as the SharePoint people picker does. Returns their email and, if they have used the current site, their user id. People columns take either one.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', minLength: 2, maxLength: 200, description: 'Part of a name, or an email address.' },
        top: { type: 'integer', minimum: 1, maximum: 10, description: `Most people to return. Default ${DEFAULT_TOP}.` }
      },
      required: ['query'],
      additionalProperties: false
    },
    async execute({ query, top = DEFAULT_TOP }) {
      const { PrincipalSource, PrincipalType } = await loadPnp();
      const sp = await getSp(context);
      const entities = await sp.profiles.clientPeoplePickerSearchUser({
        QueryString: query,
        MaximumEntitySuggestions: top,
        PrincipalSource: PrincipalSource.All,
        PrincipalType: PrincipalType.User,
        AllowEmailAddresses: true
      });
      const people = entities.filter((entity) => entity.EntityType === 'User').slice(0, top);

      // The people picker searches the whole directory. Only people who have used this site have an id here.
      const ids = await Promise.all(
        people.map((person) =>
          sp.web.siteUsers
            .getByLoginName(person.Key)
            .select('Id')<{ Id: number }>()
            .then(
              (user) => user.Id,
              (error: unknown) => {
                if (isNotFound(error)) {
                  return null;
                }
                throw error;
              }
            )
        )
      );

      return {
        people: people.map((person, index) => ({
          name: person.DisplayText,
          ...(person.EntityData?.Email ? { email: person.EntityData.Email } : {}),
          ...(person.EntityData?.Title ? { jobTitle: person.EntityData.Title } : {}),
          ...(person.EntityData?.Department ? { department: person.EntityData.Department } : {}),
          id: ids[index]
        })),
        ...(ids.includes(null)
          ? {
              note: 'People with id null have not used this site. Give their email address to people columns instead.'
            }
          : {})
      };
    }
  });
}
