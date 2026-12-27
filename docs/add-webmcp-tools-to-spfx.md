---
title: How to add WebMCP tools to an SPFx web part
description: Register a WebMCP tool from a SharePoint Framework web part with the spfx-webmcp npm library, with TypeScript code for input validation, errors, cleanup and write confirmation.
last_modified_at: 2026-12-26
---

# How to add WebMCP tools to an SPFx web part

**Install the `spfx-webmcp` npm package, call `getToolRegistry().register()` in `onInit`, and unregister the tool in `onDispose`.** The registry validates input, asks the user before writes, and offers the tool to the browser through `document.modelContext`.

```bash
npm install spfx-webmcp
```

## Register a tool

In this example, `this._news` stands for your own data service.

```ts
import { getToolRegistry, ToolError, type ToolHandle } from 'spfx-webmcp';

export default class NewsWebPart extends BaseClientSideWebPart<{}> {
  private _tool: ToolHandle | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    this._tool = getToolRegistry().register<{ category: string }>(
      {
        name: 'contoso.news.list',
        title: 'List news',
        description: 'Returns the latest news posts in a category.',
        access: 'read',
        inputSchema: {
          type: 'object',
          properties: { category: { type: 'string', description: 'News category.' } },
          required: ['category'],
          additionalProperties: false
        },
        execute: async ({ category }) => {
          const posts = await this._news.getLatest(category);
          if (!posts) {
            throw new ToolError('NOT_FOUND', `There is no category called "${category}".`);
          }
          return { posts };
        }
      },
      { owner: this.manifest.id }
    );
  }

  protected onDispose(): void {
    this._tool?.unregister();
    super.onDispose();
  }
}
```

## Why not call document.modelContext directly?

You can, but these parts are then yours to handle:

- **Validation.** In our tests, Chrome 158 and Edge 159 passed input that violated the schema straight to the tool. The registry checks it first.
- **Errors.** Browsers reduce a thrown error to "Tool execution failed." The registry returns `{ ok: false, error: { code, message } }`, so the agent can correct itself.
- **Name conflicts.** Two solutions on a page cannot use the same tool name. The registry tracks who owns each one.
- **Cleanup.** SharePoint changes pages without reloading, so a tool can outlive its web part unless it is removed.
- **API changes.** WebMCP is a draft. For example, `navigator.modelContext` was removed in Chrome 152, and in December 2026 the specification moved registration to `window.toolManager`. The library keeps all browser calls in one file and uses whichever API the browser has.

## How do I ask the user before a write?

Set `access: 'write'`. The registry then shows a confirmation dialog before `execute` runs. Add `prepare` to check the input and describe the exact change.

The spfx-webmcp extension supplies the dialog. If it may not be deployed, add your own with `addConfirmationProvider`, for example `createFluentConfirmationProvider()` from `spfx-webmcp/fluent`, which needs React 18 and Fluent UI 8. Without a dialog, write calls are refused.

## What if the web part is on the page twice?

Both instances share the tool name, and calls go to one of them. By default that is the one added last. To make it the one the user last clicked in or moved the focus to, add this after registering:

```ts
this._stopActivating = activateOnInteraction(this.domElement, [this._tool]);
```

Import `activateOnInteraction` from `spfx-webmcp`, and call `this._stopActivating()` in `onDispose`.

## What about application customizers?

SharePoint can start an application customizer again without disposing it. Register with `onExisting: 'replace'` there.

## How do I test a tool?

Use the **WebMCP tool inspector** web part in the repository. It lists every registered tool and runs it with JSON you enter, in any browser, with or without WebMCP.

## Complete examples

- [Contacts web part](https://github.com/mfishmansd/spfx-webmcp/blob/main/samples/webpart-custom-tools/src/webparts/teamContacts/TeamContactsWebPart.ts): one read tool that shares its data function with the web part.
- [Help desk board](https://github.com/mfishmansd/spfx-webmcp/blob/main/samples/help-desk/README.md): write tools, and a page that reacts to the agent.
- [Chart explorer](https://github.com/mfishmansd/spfx-webmcp/blob/main/samples/chart-explorer/README.md): the agent knows which point the user clicked.
- [Architecture](https://github.com/mfishmansd/spfx-webmcp/blob/main/docs/architecture.md): how solutions share one registry.
