# spfx-webmcp: Step 0 research

Date: 2026-12-12. This is the research done before the project was built. For the result, see [architecture.md](architecture.md).

Evidence labels: **[tested]** = run locally for this document; **[source]** = read in the primary source; **[reported]** = third-party claim, not verified here.

## TL;DR

The project is viable and no equivalent was found, but the API differs materially from the original plan.

| # | Finding | Recommended change to the plan |
|---|---|---|
| 1 | The API is `document.modelContext`. `navigator.modelContext` was removed in Chrome 152. | Target `document.modelContext` only. No legacy fallback. |
| 2 | `provideContext`, `clearContext` and `unregisterTool` no longer exist. Tools are removed by aborting an `AbortSignal`. | Registry keeps one `AbortController` per tool. |
| 3 | `registerTool` is async and rejects duplicate names. | Registry tracks ownership and settles conflicts before calling the browser. |
| 4 | Browsers do not validate input against the schema, and thrown errors reach the agent only as "Tool execution failed." | Validate in core. Return an error envelope; never throw. |
| 5 | **Claude in Chrome does not discover WebMCP tools.** It can reportedly call them through page JavaScript when told to. Copilot in Edge does not use them either. | Correct the README claims. Test native discovery in the ChatGPT desktop app; test Claude with an explicit prompt. |
| 6 | An in-page confirmation dialog can be clicked by an agent that controls the page. | Keep it, but document it as a guard against mistakes, not a security boundary. |
| 7 | On SharePoint, Chrome and Edge need a testing flag or a per-tenant origin trial token. Both trials are reported to end 2027-03-30. | Add an `originTrialTokens` customizer property. |
| 8 | Prior art exists (SPWebMCP, Elio Struyf's demo, one PnP sample), but no reusable SPFx library. | Proceed, credit all three, and state the differences. |

## 1. WebMCP API surface

Sources: [spec](https://webmachinelearning.github.io/webmcp/) and [repo](https://github.com/webmachinelearning/webmcp) at commit `1fb314b` (2026-12-10); [Chrome's change log](https://developer.chrome.com/docs/ai/webmcp/updates). This is a Community Group draft, not a W3C Standard, and it changes most months.

```ts
// Secure contexts only
interface ModelContext extends EventTarget {
  registerTool(tool: ModelContextTool, options?: { signal?: AbortSignal; exposedTo?: string[] }): Promise<void>;
  getTools(options?: { fromOrigins?: string[] }): Promise<Tool[]>;
  executeTool(tool: Tool, input?: object, options?: { signal?: AbortSignal }): Promise<string>;
  waitForToolsUntil(promise: Promise<unknown>): void; // Chrome 160+
  // events: toolchange, toolactivated, toolcancel
}

interface ModelContextTool {
  name: string;          // 1-128 chars: A-Z a-z 0-9 _ - .
  title?: string;
  description: string;   // must be non-empty
  inputSchema?: object;
  outputSchema?: object; // Chrome 159+
  execute(input: object, options: { signal: AbortSignal }): Promise<any>;
  annotations?: {
    readOnlyHint?: boolean;
    untrustedContentHint?: boolean;
    consequentialHint?: boolean;
    debugging?: boolean;
  };
}
```

### Behavior that shapes the design

Tested in headless Chrome 158 and Edge 159 with WebMCP features enabled, and in Chrome 158 with the W3C polyfill. All three behaved the same on these points.

| Behavior | Result |
|---|---|
| `navigator.modelContext` | Absent **[tested]** |
| Without the feature enabled | `document.modelContext` absent in both browsers **[tested]** |
| Dotted names such as `sp.list.query` | Accepted **[tested]** |
| Input that violates `inputSchema` | **Passed to `execute` anyway** **[tested]** |
| Duplicate name | Rejects with `InvalidStateError` **[tested]** |
| Abort the signal, then register the same name again | Works **[tested]** |
| `execute` returns an object | Caller receives a JSON string **[tested]** |
| `execute` throws | Caller sees `OperationError: Tool execution failed.` and no detail **[tested]** |
| `waitForToolsUntil` | Missing in Chrome 158 and Edge 159; must be feature-detected **[tested]** |

### API history

| Chrome | Change |
|---|---|
| 147 | `provideContext` and `clearContext` removed |
| 148 | `unregisterTool` replaced by `AbortSignal` |
| 150 / 152 | `navigator.modelContext` deprecated / removed |
| 151 | `registerTool` returns a Promise |
| 153 | `execute` receives an `AbortSignal` |
| 155 | `executeTool` takes an object, not a JSON string |
| 159 / 160 | `outputSchema` added / `waitForToolsUntil` and the `Tool` interface added |
| Not in a browser we have tested | Specification of 2026-12-24: registration moves to `window.toolManager.registerTool()`, the description and schemas go under `naturalLanguageProperties`, `outputSchema` is required, the boolean hints become `effectHint`, `outputTrustHint` and `audienceHint`, and `ToolSource` replaces `getTools()`. On 2026-12-29 the `signal` that unregisters a tool moved from the second argument of `registerTool()` into the tool itself; the library passes it in both places. The library registers there when it exists and with `document.modelContext` otherwise. |

### Chrome's authoring guidance

From [secure tools](https://developer.chrome.com/docs/ai/webmcp/secure-tools) and [best practices](https://developer.chrome.com/docs/ai/webmcp/best-practices):

- Suggested budgets: 500 characters per tool description, 150 per parameter description, 30 per name, and **1,500 per tool output**. `sp.page.getCurrent`, `sp.search.query` and `sp.list.query` therefore need truncation and paging from the start.
- Set `untrustedContentHint` on tools that return user-generated content. That covers nearly all SharePoint content.
- Set `consequentialHint` on high-stakes or irreversible actions.

## 2. Browser and agent support

| Browser / agent | Status | Evidence |
|---|---|---|
| Chrome | Origin trial from 149; flag `chrome://flags/#enable-webmcp-testing` | [source]; end at Chrome 162 / 2027-03-30 is [reported] |
| Edge | Separate origin trial from 150; flag `edge://flags/#enable-webmcp-testing` | [source]; end date 2027-03-30 is [reported] |
| ChatGPT desktop, built-in browser | Supported; discovers tools automatically, on by default | [source] for support; details [reported] |
| Opera AI, Opera Neon | Supported | [source] |
| Brave Leo | Expected in stable on 2027-01-05 | [source] |
| **Claude in Chrome** | **No discovery.** Can call tools via page JavaScript when told to | [reported]; open request [#76809](https://github.com/anthropics/claude-code/issues/76809) |
| **Copilot in Edge** | **Does not use WebMCP tools yet.** A webmcp-labs maintainer said in October 2026 there is no public way to test it; an open report says the Copilot drawer in Edge Canary ignores page tools even with flags on | [reported]; [webmcp-labs #17](https://github.com/MicrosoftEdge/webmcp-labs/issues/17) |
| Gemini in Chrome | Expected early 2027 | [reported] |
| Playwright MCP, Chrome DevTools MCP | Supported when Chrome starts with WebMCP enabled | [reported] |
| Firefox, Safari | Standards positions only | [source] |

Sources: the spec repo's [implementation status](https://github.com/webmachinelearning/webmcp/blob/main/implementation-status.md) and the community [ecosystem tracker](https://webmcp.com/ecosystem-tracker).

### What this means for Claude in Chrome

The tools will not appear in Claude by themselves. The workable route is a prompt such as:

> This page registers WebMCP tools. Use page JavaScript to list them with `document.modelContext.getTools()`, then run the right one with `document.modelContext.executeTool(tool, input)`.

This should also work with the polyfill, with no browser flag, because the calls run in the page. **That is an inference and has not been tested on SharePoint.**

### Polyfill

Use [`@w3c/webmcp-polyfill`](https://www.npmjs.com/package/@w3c/webmcp-polyfill) 0.2.2 (Apache-2.0, about 22 KB for the standalone build) with `webmcp-types` 0.2.1 (needs TypeScript 5.0+). The `@mcp-b/webmcp-polyfill` and `@mcp-b/webmcp-types` packages are deprecated in their favor.

The polyfill lets pages register and call tools. It does **not** connect them to a browser's built-in agent. Plan: bundle it, load it only when an admin opts in, default off.

### Enabling WebMCP on a tenant

- Development: the browser flag.
- Wider pilots: register `https://<tenant>.sharepoint.com` for each browser's trial. Chrome documents injecting tokens from JavaScript, which an application customizer can do. **Not verified for WebMCP on SharePoint.**
- Chrome and Edge tokens are separate.

## 3. Prior art

Searched on 2026-12-12: GitHub repositories and code, npm, the PnP and SharePoint GitHub organizations, and the web. No SPFx library, shared registry or tenant-deployable WebMCP package was found. The npm name `spfx-webmcp` was unclaimed; this project published it on 2026-12-14. Private or unindexed work would not appear.

### SPWebMCP (Mohamad Hijazi)

[github.com/mohamadhijazi/SPWebMCP](https://github.com/mohamadhijazi/SPWebMCP), published in September 2026.

**License: none.** Default copyright applies, so no code may be copied or adapted without the author's permission. This project credits it and does not reuse it.

One plain JavaScript file (417 lines) hosted in Site Assets. Its bundled instructions call it a blueprint for SharePoint **on-premises**, and it depends on the global `_spPageContextInfo`. It was not run for this review.

What it does well:

- Calls `document.modelContext.registerTool()`, matching the current spec.
- `create_list` supports 11 column types (Text, Note, Number, Currency, DateTime, Boolean, Choice, MultiChoice, URL, Lookup, User) by building field XML for `createfieldasxml`, with per-type checks on choices, lookup list, length and decimals.
- Escapes field XML and OData list titles.

### Elio Struyf: WebMCP in an SPFx extension

- Demo: [Supporting WebMCP within an SPFx extension](https://www.youtube.com/watch?v=A1FOT8UYRCg) (listed by PnP on 2026-11-07), first shown on the [2026-09-03 community call](https://www.youtube.com/watch?v=pJjt48qvtP0).
- It adds WebMCP tools to the SPFx extension of a translation product: one lists the available languages, one translates pages and documents, and one returns the status.
- It shows the tools in Google's WebMCP inspector and in Claude in the browser, which translates a live SharePoint page into French and German.
- Its main point is that the business logic already exists in web parts and extensions, so it can be reused, in the user's own browser session.
- Related background: [PointFire's article](https://www.pointfire.com/blogs/the-dual-use-web-is-coming-why-webmcp-and-spfx-are-a-powerful-combination).
- **No public source code was found** as of 2026-12-12. This summary is based on the transcript of the demo.

### PnP sample: Smart Support Request (Valeras Narbutas)

[pnp/sp-dev-fx-webparts PR #6662](https://github.com/pnp/sp-dev-fx-webparts/pull/6662), open since 2026-11-11. An SPFx 1.24.1 web part exposing one tool that fills a mock form. It makes no SharePoint calls and has no shared registry. A reviewer asked for a clearer SPFx purpose or a SharePoint-backed operation, which suggests PnP would welcome what this project offers.

### How spfx-webmcp differs

| | SPWebMCP | Struyf demo | PnP sample | spfx-webmcp (planned) |
|---|---|---|---|---|
| Packaging | Script in Site Assets | SPFx extension | SPFx web part | npm library + tenant-wide `.sppkg` |
| Scope | 4 fixed tools | Translation | 1 mock-form tool | 9 standard tools + custom tools |
| Shared registry | No | Not mentioned | No | Yes |
| Confirmation before writes | No | Not mentioned | User submits the form | Yes, on by default |
| Admin allowlist | No | Not mentioned | No | Yes |
| Public code / license | Yes / none | Not found | Yes / PnP repo terms | Yes / MIT |

## 4. SPFx baseline

| Item | Version |
|---|---|
| SPFx | **1.24.2**, released 2026-11-20 |
| Node.js | 22.14+, 24 or 26 (Microsoft recommends 26 LTS for new environments) |
| TypeScript | Build rig ships 5.3.3; documented range up to 5.8 |
| React | 18.3.1 exactly |
| Fluent UI | `@fluentui/react` v8 is what SPFx itself depends on |
| Toolchain | Heft, not gulp |

Sources: [1.24.2 release notes](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/release-1.24.2), [compatibility reference](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/compatibility), npm package metadata.

- Microsoft's [November 2026 roadmap](https://devblogs.microsoft.com/microsoft365dev/copilot-ux-components-now-available-in-cowork-with-plugins-spfx-roadmap-update-for-november-2026/) does not mention WebMCP. SPFx 1.25 is planned for December 2026 or January 2027 and previews a single page app model, which could affect navigation handling.
- SharePoint Online enforces a Content Security Policy. Bundling everything in the `.sppkg` avoids external script hosts.

## 5. Design changes proposed

1. **The registry lives on the page, not in a module.** Each `.sppkg` bundles its own copy of the library, so a module-level singleton would give every solution a separate registry. Use a versioned global keyed by `Symbol.for(...)`, with a small stable contract so mixed library versions interoperate.
2. **The registry is the source of truth.** It works without WebMCP, so the inspector does too, and it mirrors tools to the browser when `document.modelContext` exists.
3. **Ownership handles.** `register()` returns a handle, and only that handle can unregister the tool. A name conflict returns a clear error and never overwrites.
4. **Result envelope.** Always resolve with `{ ok: true, data }` or `{ ok: false, error: { code, message } }`. Codes are fixed, and raw exceptions are never passed through.
5. **Annotations.** Read tools set `readOnlyHint`; write tools set `consequentialHint`; tools returning SharePoint content set `untrustedContentHint`.
6. **Navigation.** The document survives SharePoint's partial page loads, so registered tools survive too. Page-scoped tools must read context at call time, and components must release their handles on dispose.
7. **Confirmation is a guard, not a boundary.** An agent that can click the page can click the dialog, and one that can run page script can call SharePoint REST directly. SharePoint permissions remain the real boundary. The README must say so.

## 6. Open risks

- The API is still changing. Keep every browser call in one adapter file.
- Some agents or model APIs may not accept dots in tool names. The spec allows them; test `sp.search.query` in a real agent early.
- Origin trial tokens added by script, as the extension does, are unverified for WebMCP.
- It is unknown how long each agent waits while a confirmation dialog is open.
- Nothing here has been tested on a live SharePoint tenant.
