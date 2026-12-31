# spfx-webmcp

[![CI](https://github.com/mfishmansd/spfx-webmcp/actions/workflows/ci.yml/badge.svg)](https://github.com/mfishmansd/spfx-webmcp/actions/workflows/ci.yml) [![npm](https://img.shields.io/npm/v/spfx-webmcp)](https://www.npmjs.com/package/spfx-webmcp)

Expose SharePoint to browser AI agents as [WebMCP](https://github.com/webmachinelearning/webmcp) tools.

**Guides:** [mfishmansd.github.io/spfx-webmcp](https://mfishmansd.github.io/spfx-webmcp/)

![Claude in Chrome answers "why is this one so low?" about a selected point on a SharePoint chart, then pins its explanation to the chart](docs/images/chart-explorer-demo.gif)

*The [chart explorer demo](samples/chart-explorer): select a point, ask an agent about "this one", and it breaks the data down and pins its answer to the chart.*

WebMCP is a proposed browser API that lets a page offer functions to an AI agent, each with a description and a JSON Schema. This project brings it to SharePoint Framework (SPFx):

- **An extension** that administrators deploy tenant-wide, with fifteen ready-made SharePoint tools.
- **A library** that lets any SPFx web part or extension add its own tools to the same registry.
- **An inspector web part** for developers to see and run every tool on a page.

> **Status: early.** WebMCP is a draft that changes often. The toolkit passes its unit tests, and the built extension has been checked in Chrome 158 and Edge 159. All fifteen tools have run on one live development tenant, `sp.news.list` only on a site without news, and `sp.site.getSharing` only on a site with no sharing links or external users, so describing links is covered by unit tests only. Adding a person who has not used the site yet, by email address, is covered by unit tests only. Claude in Chrome has used the [chart explorer demo](samples/chart-explorer) on that tenant in a normal conversation. It has not been used in production, so start in a development tenant.

## Tools

| Tool | Access | What it does |
|---|---|---|
| `sp.page.getCurrent` | Read | Title, URL, description and text of the page the user is viewing |
| `sp.page.getMetadata` | Read | Author, dates, version and editable columns of a site page |
| `sp.search.query` | Read | SharePoint Search with keywords or KQL |
| `sp.list.query` | Read | List items with chosen columns, filter, sorting and paging |
| `sp.list.getSchema` | Read | A list's columns, their types and allowed values, and how to set each one |
| `sp.user.checkPermission` | Read | Whether the user may do something on a site, list, item or page |
| `sp.user.resolve` | Read | Finds people by name or email, for people columns |
| `sp.site.getInfo` | Read | Site details and its lists and libraries |
| `sp.site.getAccess` | Read | Who has access to the site or a list, through which groups, and which lists have their own permissions |
| `sp.site.getSharing` | Read | External users, and sharing links with the files and folders they open |
| `sp.news.list` | Read | Latest news posts on the site or across its hub |
| `sp.page.setMetadata` | **Write** | Changes a page's title, description or other columns |
| `sp.page.createFromTemplate` | **Write** | Creates a draft page from a page template |
| `sp.list.addItem` | **Write** | Adds an item to a list |
| `sp.list.updateItem` | **Write** | Changes columns of a list item, showing old and new values |

Only the read tools are on by default. Neither page tool publishes anything. The two site tools show what the signed-in user may see: `sp.site.getAccess` needs permission to see the site's permissions, as site owners have, and the names of the members of Microsoft 365 and security groups are not listed. Times come back in the site's regional time zone with their UTC offset, such as `2026-12-10T09:00:00-08:00`, and results name the time zone. People columns take a user id or an email address; someone who has not used the site yet is added to it when the item is saved, as SharePoint's own people picker does.

## Browser and agent support

As of December 2026. Sources and evidence are in [docs/research.md](docs/research.md).

| Browser or agent | Works with these tools? |
|---|---|
| ChatGPT desktop app (built-in browser) | Yes, finds tools by itself |
| Opera AI, Opera Neon | Yes |
| Brave Leo | Expected in the stable release on January 5, 2027 |
| **Claude in Chrome** | **Only when asked.** It does not find WebMCP tools by itself ([open request](https://github.com/anthropics/claude-code/issues/76809)). See [Use it with Claude in Chrome](#use-it-with-claude-in-chrome) |
| **Copilot in Edge** | **Not yet.** Edge supports WebMCP behind a flag or origin trial, but Copilot does not use the tools, and Microsoft has no public way to test it ([report](https://github.com/MicrosoftEdge/webmcp-labs/issues/17)) |
| Gemini in Chrome | Expected in early 2027 |

Chrome and Edge also need WebMCP switched on, in one of these ways:

- **For yourself:** enable `chrome://flags/#enable-webmcp-testing` or `edge://flags/#enable-webmcp-testing` and restart.
- **For a pilot group:** register `https://<tenant>.sharepoint.com` for the [Chrome](https://developer.chrome.com/origintrials/#/register_trial/4163014905550602241) or [Edge](https://developer.microsoft.com/en-us/microsoft-edge/origin-trials/trials/0b76fe60-b266-458e-a285-04e375c0c31a) origin trial and add the token to `originTrialTokens`. This has not been verified on SharePoint yet.

Without WebMCP the extension does nothing visible and the page works as usual.

## Install for a tenant

You need to be a SharePoint administrator.

1. Build `spfx-webmcp.sppkg` (see [Build](#build)).
2. In the SharePoint admin center, go to **More features > Apps > Open** and upload the package.
3. Choose **Enable this app and add it to all sites**. To try it on one site first, choose **Only enable this app** and add the app to that site.
4. To change the settings, open the app catalog site, then **Site contents > Tenant Wide Extensions**, and edit **Component Properties** of *SharePoint tools for AI agents (WebMCP)*.

The package requests no API permissions, so there is nothing to approve.

### Settings

```json
{
  "enabledTools": ["sp.page.getCurrent", "sp.search.query", "sp.list.addItem"],
  "confirmWrites": true
}
```

| Property | Default | Meaning |
|---|---|---|
| `enabledTools` | All read tools | The standard tools to offer. Write tools must be listed to be available. `[]` turns all of them off |
| `confirmWrites` | `true` | Ask the user before every write. Applies to all solutions on the page |
| `confirmationTimeoutSeconds` | `120` | How long to wait for an answer, up to 600 |
| `originTrialTokens` | None | Chrome or Edge origin trial tokens |
| `usePolyfill` | `false` | Provide the API in browsers without it. Built-in agents still do not see the tools, but page scripts do |
| `debug` | `false` | Log full exceptions to the browser console. They can contain sensitive data |

These settings apply to every site. Adding the extension to a single site with other settings has no effect while it is deployed tenant-wide, because the tenant-wide copy starts last and replaces the other one's tools.

`enabledTools` covers the standard tools only. Tools from other solutions are controlled by deploying or removing those solutions.

## Add tools from your own solution

```bash
npm install spfx-webmcp
```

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

Good to know:

- **Names** need a namespace, such as `contoso.news.list`. Two solutions cannot use the same name: the second `register` call throws a `ToolRegistrationError`.
- **`access: 'write'`** makes the registry ask the user first. Add `prepare` to check the input and describe the exact change in the dialog.
- **Input** is validated against your schema before `execute` runs.
- **Results** always arrive as `{ ok: true, data }` or `{ ok: false, error: { code, message } }`. Throw `ToolError` for problems the agent should know about. Any other exception becomes a generic message with a correlation id.
- **Always unregister** in `onDispose`. SharePoint changes pages without reloading, so tools would otherwise outlive your component.
- **Several instances on one page** share a tool name, and calls go to one of them. Call `activateOnInteraction(this.domElement, [this._tool])` after registering, so that it is the one the user last clicked in or moved the focus to. Otherwise it is the one added last. The function it returns stops this; call it in `onDispose`.
- **Application customizers** can be started again without being disposed. Register with `onExisting: 'replace'` there.
- **Writing without the extension:** write tools need something that can ask the user. If the extension may not be deployed, add your own dialog with `addConfirmationProvider`, for example `createFluentConfirmationProvider()` from `spfx-webmcp/fluent` (React 18 and Fluent UI 8).

A complete example is in [samples/webpart-custom-tools](samples/webpart-custom-tools). For one with write tools and a page that reacts to the agent, see the [help desk demo](samples/help-desk).

## Try the tools

### Tool inspector

Deploy `spfx-webmcp-tool-inspector.sppkg` and add the **WebMCP tool inspector** web part to a page. It shows every registered tool, its schema and whether the browser accepted it, and runs tools with JSON you enter. It works in any browser, with or without WebMCP.

### Help desk demo

A request board that changes in front of you while you talk to an agent. See the [two-minute demo script](samples/help-desk/README.md).

### Chart explorer demo

A chart that you and an agent look at together. Click a point, ask "why is this one so low?", and the agent knows which one you mean. See the [two-minute demo script](samples/chart-explorer/README.md).

### Use it with Claude in Chrome

Switch on the browser flag, or set `usePolyfill` to `true`. Open a SharePoint page and ask:

> This page has WebMCP tools. Use page JavaScript to list them with `await document.modelContext.getTools()`, and run one with `await document.modelContext.executeTool(tool, input)`. Then find the five most recently changed items in the "Tasks" list. If a confirmation dialog appears, leave it for me.

### Standard tools to try

Once the agent can see the tools, ask in plain language. Put a list's or person's real name in place of the examples. The agent picks the tools itself, and the more useful requests combine several.

| Ask | Tools the agent uses |
|---|---|
| "What is this page about, and who last changed it?" | `sp.page.getCurrent`, `sp.page.getMetadata` |
| "What lists does this site have? What columns does Tasks have, and which are required?" | `sp.site.getInfo`, `sp.list.getSchema` |
| "Show me the open items in Tasks that are due this week." | `sp.list.getSchema`, `sp.list.query` |
| "Find the latest budget spreadsheets across SharePoint." | `sp.search.query` |
| "What's new on this site, and across our hub?" | `sp.news.list` |
| "Can I edit the Tasks list?" | `sp.user.checkPermission` |
| "Who can see this site, and is anything shared outside the company?" | `sp.site.getAccess`, `sp.site.getSharing` |
| "Add a task to review the Q1 plan, due Friday, and assign it to Ada Lovelace." | `sp.list.getSchema`, `sp.user.resolve`, `sp.list.addItem` |
| "Mark task 42 as done and reassign it to Grace Hopper." | `sp.user.resolve`, `sp.list.updateItem` |
| "Change this page's description to a one-line summary of its content." | `sp.page.getCurrent`, `sp.page.setMetadata` |
| "Start a draft page called Holiday hours from our news template." | `sp.page.createFromTemplate` |

The write tools must be on the administrator's `enabledTools` list, and each change waits for you to choose **Allow**.

## Security model

- **Runs as the user.** Tools use the signed-in user's browser session and SharePoint's own permission checks. There is no elevation, no app-only access and no service of our own.
- **Stays in SharePoint.** The only requests go to the current SharePoint site. An agent receives the results, so its provider's data terms apply to whatever it reads.
- **Off unless allowed.** Write tools must be on the administrator's allowlist.
- **Asks before writing.** The dialog shows the exact target and values, and what was confirmed is what runs.
- **Says little when it fails.** Agents never see raw exceptions or SharePoint response bodies.

Know the limits:

- **The confirmation dialog is a guard against mistakes, not a security boundary.** An agent that can click on the page can click **Allow**. One that can run page scripts can call SharePoint directly, or turn confirmation off, with or without this project. SharePoint permissions are the real boundary.
- **Page content can contain instructions aimed at the agent** (prompt injection). Tools mark SharePoint content as untrusted, but it is up to the agent to respect that. Be careful about enabling write tools on sites where many people can edit.

## Build

Requires Node.js 22.14+, 24 or 26.

```bash
npm install
npm run build
npm test
```

`npm run build` builds the library, the extension and all four samples. To build only what you need, build the library first, then one package:

```bash
npm run build -w spfx-webmcp
npm run build -w @spfx-webmcp/extension          # the extension
npm run build -w @spfx-webmcp/sample-chart-explorer   # a sample
```

The samples are `@spfx-webmcp/sample-chart-explorer`, `sample-help-desk`, `sample-tool-inspector` and `sample-custom-tools`.

| Package | Output |
|---|---|
| [packages/core](packages/core) | The `spfx-webmcp` library |
| [packages/extension](packages/extension) | `packages/extension/sharepoint/solution/spfx-webmcp.sppkg` |
| [samples/webpart-custom-tools](samples/webpart-custom-tools) | `samples/webpart-custom-tools/sharepoint/solution/spfx-webmcp-sample-custom-tools.sppkg` |
| [samples/tool-inspector](samples/tool-inspector) | `samples/tool-inspector/sharepoint/solution/spfx-webmcp-tool-inspector.sppkg` |
| [samples/help-desk](samples/help-desk) | `samples/help-desk/sharepoint/solution/spfx-webmcp-help-desk.sppkg` |
| [samples/chart-explorer](samples/chart-explorer) | `samples/chart-explorer/sharepoint/solution/spfx-webmcp-chart-explorer.sppkg` |

The library and the extension have separate version numbers; see the [changelog](CHANGELOG.md) for what changed in each.

See [docs/architecture.md](docs/architecture.md) for how the parts fit together, and [CONTRIBUTING.md](CONTRIBUTING.md) to help.

## Credits

- **[Elio Struyf](https://www.eliostruyf.com)** demonstrated WebMCP tools in an SPFx extension, used by Claude in the browser, on the September 3, 2026 community call. Watch [Supporting WebMCP within an SPFx extension](https://www.youtube.com/watch?v=A1FOT8UYRCg).
- **[Mohamad Hijazi](https://github.com/mohamadhijazi)** explored the same idea in [SPWebMCP](https://github.com/mohamadhijazi/SPWebMCP), a script for Site Assets with tools for lists.
- **[Valeras Narbutas](https://github.com/ValerasNarbutas)** proposed a [PnP sample](https://github.com/pnp/sp-dev-fx-webparts/pull/6662) of a web part with a WebMCP tool.

No code from these projects is used here. What this one adds is a registry shared between solutions, tenant-wide deployment, an administrator allowlist, and confirmation before writes.

## License

[MIT](LICENSE). The extension bundles the [W3C WebMCP polyfill](https://github.com/w3c-oss/webmcp-polyfill), which is licensed under Apache-2.0.
