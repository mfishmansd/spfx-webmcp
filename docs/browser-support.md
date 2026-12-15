---
title: Which browsers and AI agents support WebMCP?
description: WebMCP support in ChatGPT, Claude in Chrome, Copilot in Edge, Gemini, Opera and Brave as of December 2026, including how to switch it on in Chrome and Edge.
last_modified_at: 2026-12-14
---

# Which browsers and AI agents support WebMCP?

**As of December 2026, the ChatGPT desktop app, Opera AI and Opera Neon support WebMCP tools. Claude in Chrome can use them only when told to, and Copilot in Edge does not use them yet.** Chrome and Edge have the API behind a flag or an origin trial.

| Browser or agent | Uses WebMCP tools? |
|---|---|
| ChatGPT desktop app (built-in browser) | Yes, finds tools by itself |
| Opera AI, Opera Neon | Yes |
| Claude in Chrome | Only when asked |
| Copilot in Edge | Not yet |
| Brave Leo | Expected in the stable release on January 5, 2027 |
| Gemini in Chrome | Expected in early 2027 |
| Firefox, Safari | No; standards positions only |

This combines primary sources with some third-party reports that we have not verified ourselves. The [research notes](https://github.com/mfishmansd/spfx-webmcp/blob/main/docs/research.md) label which is which.

## Does Copilot in Edge support WebMCP?

No, not as of December 2026. Edge has the WebMCP API behind a flag or origin trial, but Copilot does not use the tools that pages register. Microsoft has no public way to test it, according to [this report](https://github.com/MicrosoftEdge/webmcp-labs/issues/17).

## Does Claude in Chrome support WebMCP?

Only when asked. Claude in Chrome does not discover WebMCP tools by itself; there is an [open request](https://github.com/anthropics/claude-code/issues/76809). It can call them through page JavaScript if you tell it to, and has done so with the spfx-webmcp chart explorer demo on a live SharePoint tenant. The [setup guide]({{ '/use-webmcp-in-sharepoint/' | relative_url }}#using-claude-in-chrome) has a prompt to copy.

## How do I turn on WebMCP in Chrome or Edge?

**For yourself,** enable the flag and restart the browser:

- Chrome: `chrome://flags/#enable-webmcp-testing`
- Edge: `edge://flags/#enable-webmcp-testing`

**For a group,** register your site for the [Chrome](https://developer.chrome.com/origintrials/#/register_trial/4163014905550602241) or [Edge](https://developer.microsoft.com/en-us/microsoft-edge/origin-trials/trials/0b76fe60-b266-458e-a285-04e375c0c31a) origin trial. Each browser needs its own token. spfx-webmcp has a setting for these tokens, but it has not been verified on SharePoint yet.

## Does a polyfill make WebMCP work everywhere?

No. A polyfill lets a page register and call tools in any browser, but it does not connect them to the browser's built-in agent. An agent that can run page JavaScript can still call them.
