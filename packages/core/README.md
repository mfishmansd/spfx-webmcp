# spfx-webmcp

A shared WebMCP tool registry for SharePoint Framework solutions. Every SPFx component on a page adds its tools to the same registry, which validates input, asks the user before writes and offers the tools to browser AI agents.

```ts
import { getToolRegistry } from 'spfx-webmcp';

const handle = getToolRegistry().register(
  {
    name: 'contoso.greeting.get',
    description: 'Returns a greeting.',
    access: 'read',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    execute: () => ({ greeting: 'Hello' })
  },
  { owner: this.manifest.id }
);

// In onDispose:
handle.unregister();
```

`spfx-webmcp/fluent` contains the Fluent UI confirmation dialog. It needs React 18 and Fluent UI 8.

The project README covers the full guide, the ready-made SharePoint tools and the security model. MIT license.
