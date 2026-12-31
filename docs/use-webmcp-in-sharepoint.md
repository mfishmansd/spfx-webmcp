---
title: How to use WebMCP in SharePoint
description: Deploy the open-source spfx-webmcp extension to SharePoint Online, switch on WebMCP in Chrome or Edge, and ask an AI agent to search, read and update lists and pages.
last_modified_at: 2026-12-14
---

# How to use WebMCP in SharePoint

**To use WebMCP in SharePoint, deploy an SPFx extension that registers tools on each page, then open the site in a browser and agent that support WebMCP.** The open-source [spfx-webmcp](https://github.com/mfishmansd/spfx-webmcp) extension provides fifteen SharePoint tools. It requests no API permissions.

## 1. Build the package

You need Node.js 22.14 or later in version 22, or version 24 or 26.

```bash
git clone https://github.com/mfishmansd/spfx-webmcp.git
cd spfx-webmcp
npm install
npm run build
```

The extension is now at `packages/extension/sharepoint/solution/spfx-webmcp.sppkg`.

## 2. Deploy it

You need to be a SharePoint administrator. Start in a development tenant.

1. In the SharePoint admin center, go to **More features > Apps > Open** and upload the package.
2. Choose **Only enable this app** to try it on one site, then add the app to that site. Choose **Enable this app and add it to all sites** for the whole tenant.

## 3. Switch on WebMCP in the browser

In Chrome or Edge, enable the flag and restart:

- Chrome: `chrome://flags/#enable-webmcp-testing`
- Edge: `edge://flags/#enable-webmcp-testing`

The agent needs to support WebMCP too. See [which browsers and agents do]({{ '/browser-support/' | relative_url }}).

## 4. Ask the agent

Open a SharePoint page and ask in plain language. Use your own list and people names.

| Ask | Tools the agent uses |
|---|---|
| "What is this page about, and who last changed it?" | `sp.page.getCurrent`, `sp.page.getMetadata` |
| "Show me the open items in Tasks that are due this week." | `sp.list.getSchema`, `sp.list.query` |
| "Find the latest budget spreadsheets across SharePoint." | `sp.search.query` |
| "Mark task 42 as done and reassign it to Grace Hopper." | `sp.user.resolve`, `sp.list.updateItem` |

### Using Claude in Chrome

Claude in Chrome does not find WebMCP tools by itself, so start with this prompt:

> This page has WebMCP tools. Use page JavaScript to list them with `await document.modelContext.getTools()`, and run one with `await document.modelContext.executeTool(tool, input)`. Then find the five most recently changed items in the "Tasks" list. If a confirmation dialog appears, leave it for me.

## Which SharePoint tools are included?

| Tool | Access | What it does |
|---|---|---|
| `sp.page.getCurrent` | Read | Title, URL, description and text of the current page |
| `sp.page.getMetadata` | Read | Author, dates, version and editable columns of a page |
| `sp.search.query` | Read | SharePoint Search with keywords or KQL |
| `sp.list.query` | Read | List items with chosen columns, filter, sorting and paging |
| `sp.list.getSchema` | Read | A list's columns, types and allowed values |
| `sp.user.checkPermission` | Read | Whether the user may do something on a site, list, item or page |
| `sp.user.resolve` | Read | Finds people by name or email |
| `sp.site.getInfo` | Read | Site details and its lists and libraries |
| `sp.site.getAccess` | Read | Who has access to the site or a list, and through which groups |
| `sp.site.getSharing` | Read | External users, and sharing links with what they open |
| `sp.news.list` | Read | Latest news on the site or across its hub |
| `sp.page.setMetadata` | Write | Changes a page's title, description or other columns |
| `sp.page.createFromTemplate` | Write | Creates a draft page from a template |
| `sp.list.addItem` | Write | Adds an item to a list |
| `sp.list.updateItem` | Write | Changes columns of a list item |

## How do I let agents make changes?

Only the read tools are on by default. An administrator turns on write tools by naming them in the extension's settings: open the app catalog site, then **Site contents > Tenant Wide Extensions**, and edit **Component Properties**.

```json
{
  "enabledTools": ["sp.page.getCurrent", "sp.list.query", "sp.list.getSchema", "sp.list.addItem"],
  "confirmWrites": true
}
```

This list replaces the default, so include every tool you want. With `confirmWrites` on, the user sees the exact change and chooses **Allow** or **Cancel** each time. Read [the security model]({{ '/security/' | relative_url }}) before you turn on writes.
