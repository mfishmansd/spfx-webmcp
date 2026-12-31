---
title: WebMCP tools for SharePoint
description: spfx-webmcp is an open-source SharePoint Framework library and extension that lets browser AI agents search, read and update SharePoint through WebMCP, as the signed-in user.
last_modified_at: 2026-12-14
---

# WebMCP tools for SharePoint

**spfx-webmcp is an open-source SharePoint Framework (SPFx) toolkit that lets AI agents in the browser work with SharePoint through WebMCP.** Agents can search, read lists and pages, and make changes the user approves. Everything runs as the signed-in user, with that user's SharePoint permissions.

![Claude in Chrome answers "why is this one so low?" about a selected point on a SharePoint chart, then pins its explanation to the chart]({{ '/images/chart-explorer-demo.gif' | relative_url }}){: width="1200" height="641"}

## What is WebMCP?

[WebMCP](https://github.com/webmachinelearning/webmcp) is a proposed browser API, `document.modelContext`, that lets a web page offer functions to an AI agent. Each function has a name, a description and a JSON Schema for its input. The agent calls the function instead of guessing from what is on the screen.

It is a draft from a W3C Community Group, not a W3C Standard, and it still changes often.

## What does spfx-webmcp include?

- **A tenant-wide extension** with fifteen ready-made SharePoint tools, which an administrator deploys and controls.
- **An npm library**, [`spfx-webmcp`](https://www.npmjs.com/package/spfx-webmcp), that lets any SPFx web part or extension add its own tools.
- **A tool inspector** web part that shows and runs every tool on a page.
- **Two demos** that people and agents use together: a [chart explorer](https://github.com/mfishmansd/spfx-webmcp/blob/main/samples/chart-explorer/README.md) and a [help desk board](https://github.com/mfishmansd/spfx-webmcp/blob/main/samples/help-desk/README.md).

## Guides

- [How to use WebMCP in SharePoint]({{ '/use-webmcp-in-sharepoint/' | relative_url }}): deploy the extension and try the tools.
- [Which browsers and AI agents support WebMCP?]({{ '/browser-support/' | relative_url }}): ChatGPT, Claude, Copilot, Gemini and others.
- [How to add WebMCP tools to an SPFx web part]({{ '/add-webmcp-tools-to-spfx/' | relative_url }}): code for developers.
- [Is it safe to let AI agents use SharePoint?]({{ '/security/' | relative_url }}): permissions, confirmation and known limits.

## Is it ready for production?

Not yet. The unit tests pass and the built extension has been checked in Chrome 158 and Edge 159. All fifteen tools have run on one live development tenant, `sp.news.list` only on a site without news, and `sp.site.getSharing` only on a site with no sharing links or external users, so describing links is covered by unit tests only. It has not been used in production, so start in a development tenant.
