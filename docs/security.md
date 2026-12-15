---
title: Is it safe to let AI agents use SharePoint?
description: How spfx-webmcp limits browser AI agents in SharePoint with user permissions, an administrator allowlist and confirmation before writes, and the risks that remain.
last_modified_at: 2026-12-14
---

# Is it safe to let AI agents use SharePoint?

**With spfx-webmcp, an agent works as the signed-in user, so SharePoint's own permissions limit what it can read or change.** Write tools are off until an administrator allows them, and each write asks the user first by default. Two risks remain: the agent's provider receives what the agent reads, and page content can try to mislead the agent.

## What are the safeguards?

- **User permissions.** Tools use the signed-in user's browser session. There is no elevation and no app-only access.
- **No service in between.** The tools send requests only to the current SharePoint site. The project runs no server.
- **Administrator allowlist.** Standard write tools work only if an administrator lists them. Tools from other solutions are controlled by deploying or removing those solutions.
- **Confirmation before writes.** A dialog shows the exact target and values, and what was confirmed is what runs.
- **Limited error details.** Agents never see raw exceptions or SharePoint response bodies.

## What are the limits?

- **The confirmation dialog guards against mistakes. It is not a security boundary.** An agent that can click on the page can click **Allow**. One that can run page scripts can call SharePoint directly, with or without this project. SharePoint permissions are the real boundary.
- **Prompt injection is possible.** SharePoint content can contain instructions aimed at the agent. The tools mark content as untrusted, but the agent has to respect that. Be careful about enabling write tools on sites that many people can edit.
- **Data reaches the agent's provider.** Results go to the agent, so its provider's data terms apply to whatever it reads.

## How should I start?

1. Use a development tenant.
2. Keep the default, which is read tools only.
3. Turn on single write tools later, with `confirmWrites` left on.

To report a vulnerability, see the [security policy](https://github.com/mfishmansd/spfx-webmcp/blob/main/SECURITY.md).
