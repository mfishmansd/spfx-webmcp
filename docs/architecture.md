# Architecture

```mermaid
flowchart TB
  agent["Browser AI agent"]
  api["window.toolManager or<br/>document.modelContext<br/>(native or polyfill)"]

  subgraph page["SharePoint page"]
    registry["Shared tool registry<br/>validate, confirm, run, wrap result"]
    dialog["Confirmation dialog"]
    extension["spfx-webmcp extension<br/>standard sp.* tools"]
    webpart["Your web part<br/>contoso.* tools"]
    inspector["Tool inspector"]
  end

  rest["SharePoint REST API<br/>as the current user"]

  agent --> api --> registry
  inspector -->|runs tools| registry
  extension -->|registers| registry
  webpart -->|registers| registry
  registry -->|write tools| dialog
  registry -->|runs handler| extension & webpart
  extension & webpart --> rest
```

## The registry is shared through the page

Each `.sppkg` bundles its own copy of the `spfx-webmcp` library, so a variable inside the library would give every solution its own registry. Instead, the first copy to load stores the registry on `globalThis` under `Symbol.for('spfx-webmcp.registry.v1')`, and the others use it. It does not matter which solution loads first.

Copies can be different versions. `ToolRegistry` in `packages/core/src/types.ts` is therefore a contract: within `contractVersion` 1 it may only gain optional members. A breaking change needs a new version and a new symbol. Errors carry a symbol for the same reason, since `instanceof` fails across copies.

## What happens in a call

1. **Find** the active registration for the name.
2. **Copy and validate** the input. Later changes by the caller have no effect. Browsers do not check input against the schema, so the registry does. The validator interprets schemas, because code-generating ones need `unsafe-eval`.
3. **Prepare** (write tools only). The tool checks the details and replaces defaults such as "the current page" with a fixed target.
4. **Confirm** (write tools only). Without a dialog available the call is refused. It ends on timeout or when the agent cancels.
5. **Run** the handler, unless the component was disposed in the meantime.
6. **Wrap** the result. Calls always resolve, because browsers reduce a thrown error to "Tool execution failed."

The inspector and the browser both go through these steps.

## Ownership and navigation

SharePoint often changes pages without reloading the document, so the registry and its tools survive navigation.

- Only the handle returned by `register` can remove a tool. A name belongs to one owner at a time.
- When one owner registers a name several times, as with two instances of a web part, one of them is active. That is the newest, until the user turns to another: `activate` on its handle moves it to the front, and `activateOnInteraction` calls that on a click or focus. When the active one goes away, the one used before it takes over.
- A call stays with the instance it started on, even if the user turns to another one meanwhile.
- Standard tools read the page address and SPFx context at call time, never at registration.
- The extension removes its previous tools when SharePoint starts it again without disposing it.

## Where things are

| Path | Contents |
|---|---|
| `packages/core/src/registry.ts` | Registration, ownership and the call steps |
| `packages/core/src/browser.ts` | The only code that uses the WebMCP browser API |
| `packages/core/src/fluent` | Confirmation dialog, a separate entry point so the core needs no UI library |
| `packages/extension/src/tools` | One file per standard tool |
| `packages/extension/src/sharepoint` | Shared SharePoint helpers: pages, column values, error mapping |
| `packages/extension/src/startWebMcp.ts` | Applies the administrator's settings |

The extension loads PnPjs, the dialog and the polyfill only when they are needed, because its main file loads on every page.
