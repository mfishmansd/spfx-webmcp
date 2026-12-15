import { activateOnInteraction, ToolError, type ConfirmationDetail, type ToolDefinition, type ToolHandle, type ToolRegistry } from 'spfx-webmcp';
import type { Board } from './board';
import { PRIORITIES, STATUSES, summarize, type HelpRequest, type Priority, type Status } from './requests';

interface FindInput {
  readonly text?: string;
  readonly status?: Status;
  readonly openOnly?: boolean;
  readonly priority?: Priority;
  readonly assignee?: string;
}

interface CreateInput {
  readonly title: string;
  readonly details?: string;
  readonly location?: string;
  readonly priority?: Priority;
}

interface UpdateInput {
  readonly id: number;
  readonly status?: Status;
  readonly priority?: Priority;
  readonly assignee?: string;
  /** Set by `prepare`, never by the agent: the version the user saw in the dialog. */
  readonly version?: string;
}

const MAX_RESULTS = 25;

const STATUS_SCHEMA = { type: 'string', enum: STATUSES };
const PRIORITY_SCHEMA = { type: 'string', enum: PRIORITIES };

/** Agents have no use for the version. */
function toAnswer({ version: _version, ...request }: HelpRequest): Omit<HelpRequest, 'version'> {
  return request;
}

/** Turns what an agent writes into a stored name: "me" is the current user and "nobody" is empty. */
function resolveAssignee(assignee: string, board: Board): string {
  const name = assignee.trim();
  switch (name.toLowerCase()) {
    case 'me':
      return board.currentUser;
    case 'nobody':
      return '';
    default:
      return name;
  }
}

function findTool(board: Board): ToolDefinition<FindInput> {
  return {
    name: 'helpdesk.requests.find',
    title: 'Find requests',
    description:
      'Finds help desk requests and highlights them on the board. Without input, returns all of them. Use it before creating a request, to check for duplicates.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        text: { type: 'string', maxLength: 100, description: 'Words that must all appear in the request. Use one or two.' },
        status: STATUS_SCHEMA,
        openOnly: { type: 'boolean', description: 'Leave out requests that are done.' },
        priority: PRIORITY_SCHEMA,
        assignee: { type: 'string', maxLength: 100, description: 'A full name, "me", or "nobody" for unassigned.' }
      },
      additionalProperties: false
    },
    async execute({ assignee, ...filter }) {
      const matches = await board.find({
        ...filter,
        ...(assignee === undefined ? {} : { assignee: resolveAssignee(assignee, board) })
      });
      return { total: matches.length, requests: matches.slice(0, MAX_RESULTS).map(toAnswer) };
    }
  };
}

function summaryTool(board: Board): ToolDefinition<{ readonly days?: number }> {
  return {
    name: 'helpdesk.requests.summary',
    title: 'Summarize requests',
    description:
      'Returns help desk figures for the last days: requests reported and resolved, what is open now, and what needs attention.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: { days: { type: 'integer', minimum: 1, maximum: 90, description: 'Days to look back. Default 7.' } },
      additionalProperties: false
    },
    async execute({ days = 7 }) {
      return summarize(await board.read(), days, new Date());
    }
  };
}

function createTool(board: Board): ToolDefinition<CreateInput> {
  return {
    name: 'helpdesk.requests.create',
    title: 'Create request',
    description: 'Adds a help desk request to the board. The user is asked to confirm.',
    access: 'write',
    inputSchema: {
      type: 'object',
      properties: {
        title: { type: 'string', minLength: 1, maxLength: 150, pattern: '\\S', description: 'The problem in a few words.' },
        details: { type: 'string', maxLength: 1000 },
        location: { type: 'string', maxLength: 100, description: 'Room, desk or area.' },
        priority: { ...PRIORITY_SCHEMA, description: 'Default Normal.' }
      },
      required: ['title'],
      additionalProperties: false
    },
    async prepare({ title, details = '', location = '', priority = 'Normal' }) {
      await board.read();
      const input = { title: title.trim(), details: details.trim(), location: location.trim(), priority };
      return {
        input,
        summary: 'Add a help desk request',
        details: [
          { label: 'Problem', value: input.title },
          ...(input.details ? [{ label: 'Details', value: input.details }] : []),
          ...(input.location ? [{ label: 'Location', value: input.location }] : []),
          { label: 'Priority', value: input.priority }
        ]
      };
    },
    async execute({ title, details = '', location = '', priority = 'Normal' }) {
      const added = await board.add({
        title,
        details,
        location,
        priority,
        status: 'New',
        assignee: '',
        reportedOn: new Date().toISOString()
      });
      return toAnswer(added);
    }
  };
}

function updateTool(board: Board): ToolDefinition<UpdateInput> {
  return {
    name: 'helpdesk.requests.update',
    title: 'Update request',
    description:
      'Changes the status, priority or assignee of one help desk request. Get its id from helpdesk.requests.find. The user is asked to confirm.',
    access: 'write',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'integer', minimum: 1 },
        status: STATUS_SCHEMA,
        priority: PRIORITY_SCHEMA,
        assignee: { type: 'string', minLength: 1, maxLength: 100, description: 'A full name, "me", or "nobody".' }
      },
      required: ['id'],
      additionalProperties: false
    },
    async prepare({ id, status, priority, assignee }) {
      const request = await board.get(id);
      const wanted = {
        ...(status === undefined ? {} : { status }),
        ...(priority === undefined ? {} : { priority }),
        // Resolved now, so the dialog shows the name that will be saved.
        ...(assignee === undefined ? {} : { assignee: resolveAssignee(assignee, board) })
      };

      const changes: ConfirmationDetail[] = [];
      const compare = (label: string, before: string, after: string | undefined): void => {
        if (after !== undefined && after !== before) {
          changes.push({ label, value: `${before || 'Nobody'} → ${after || 'Nobody'}` });
        }
      };
      compare('Status', request.status, wanted.status);
      compare('Priority', request.priority, wanted.priority);
      compare('Assigned to', request.assignee, wanted.assignee);
      if (changes.length === 0) {
        throw new ToolError('INVALID_INPUT', 'Nothing would change. Provide a new status, priority or assignee.');
      }

      return {
        input: { id, ...wanted, version: request.version },
        summary: 'Update a help desk request',
        details: [{ label: 'Request', value: request.title }, ...changes]
      };
    },
    async execute({ id, version, ...changes }) {
      return toAnswer(await board.update(id, changes, version));
    }
  };
}

/**
 * Registers all tools, or none if one of the names is taken. With several of these web parts on a page, the tools
 * work with the one whose element the user last clicked in or moved the focus to.
 */
export function registerHelpDeskTools(
  registry: ToolRegistry,
  board: Board,
  owner: string,
  element: HTMLElement
): () => void {
  const handles: ToolHandle[] = [];
  const unregister = (): void => handles.forEach((handle) => handle.unregister());
  try {
    handles.push(registry.register(findTool(board), { owner }));
    handles.push(registry.register(summaryTool(board), { owner }));
    handles.push(registry.register(createTool(board), { owner }));
    handles.push(registry.register(updateTool(board), { owner }));
  } catch (error) {
    unregister();
    throw error;
  }
  const stopActivating = activateOnInteraction(element, handles);
  return () => {
    stopActivating();
    unregister();
  };
}
