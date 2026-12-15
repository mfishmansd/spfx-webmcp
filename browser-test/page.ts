import { getToolRegistry } from 'spfx-webmcp';
import { createFluentConfirmationProvider } from 'spfx-webmcp/fluent';

// Runs inside Chrome. The tests drive it through `document.modelContext`, as an agent would.
const registry = getToolRegistry();
const writes: unknown[] = [];

registry.addConfirmationProvider(createFluentConfirmationProvider());
const read = registry.register<{ name: string }>(
  {
    name: 'test.greeting.get',
    title: 'Get greeting',
    description: 'Returns a greeting.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: { name: { type: 'string' } },
      required: ['name'],
      additionalProperties: false
    },
    execute: ({ name }) => ({ greeting: `Hello ${name}` })
  },
  { owner: 'test' }
);
registry.register(
  {
    name: 'test.note.add',
    description: 'Adds a note.',
    access: 'write',
    inputSchema: { type: 'object', properties: { text: { type: 'string' } } },
    execute: (input) => {
      writes.push(input);
      return { added: true };
    }
  },
  { owner: 'test' }
);

Object.assign(window, { registry, read, writes });
