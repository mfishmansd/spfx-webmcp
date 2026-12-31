# Changelog

The library and the extension have their own version numbers, because they change at different times.

- **`spfx-webmcp`** is the npm library that solutions use to register tools.
- **The extension** is the SharePoint package administrators deploy (`spfx-webmcp.sppkg`). Its version is in the app catalog.

## Extension 0.3.0 and library 0.2.1 (2026-12-31)

### Library

- Tools register with `window.toolManager` where the browser has it, as the WebMCP specification of 2026-12-29 describes, and with `document.modelContext` otherwise. The `signal` that unregisters a tool is passed inside the tool, where the specification has had it since 2026-12-29, and as an option, where it was before. No browser we could test has the new API yet, so this is covered by unit tests only.

### Extension

- New read tools for site owners: `sp.site.getAccess` shows who has access to the site or a list, through which groups, and which lists have their own permissions. `sp.site.getSharing` shows external users and sharing links, with the files and folders they open. Both are on by default, like the other read tools, and show only what the signed-in user may see. If your settings have an `enabledTools` list, add the two names to it: a list replaces the defaults, so the new tools stay off until they are named.

## Extension 0.2.2 and library 0.2.0 (2026-12-15)

### Library

- New: `activateOnInteraction` and `activate` on tool handles. With several instances of a web part on a page, calls can go to the one the user last used. Before, they always went to the one added last. Web parts have to opt in.

### Extension

- `sp.page.setMetadata` and `sp.list.updateItem` refuse to change anything when SharePoint does not return the item's version. Before, they would have overwritten whatever was there.
- Fixed: the write tools told agents that people columns need numeric ids. They also accept email addresses, and the description now says so.

## Extension 0.2.1 (2026-12-14)

The library stays at 0.1.1.

- Fixed: `sp.page.setMetadata` could overwrite a change someone else made to the page while the dialog was open. Such changes are now refused, as `sp.list.updateItem` already did.
- Less code on every page: about 21 KB compressed instead of 49 KB. The SharePoint client loads when a tool first runs.

## Extension 0.2.0 and library 0.1.1 (2026-12-14)

### Extension

- New read tools: `sp.list.getSchema` for a list's columns and the values each takes, `sp.user.resolve` to find people, and `sp.news.list` for news on a site or across its hub.
- New write tool: `sp.list.updateItem`. The dialog shows old and new values, and the change is refused if someone edits the item while the dialog is open.
- People columns accept an email address as well as a user id. Someone who has not used the site is added to it after the user confirms.
- Times are in the site's regional time zone with their UTC offset, such as `2026-12-10T09:00:00-08:00`, and results name the time zone. Previously they were UTC.
- Fixed: a site's created time was off by the browser's UTC offset.
- Fixed: a site-scoped search whose parentheses closed early could return results from other sites. Such queries are now refused.

The new tools are off where `enabledTools` lists tools by name. Add them to turn them on.

### Library

- A registry listener that throws is now logged with its error when `debug` is on.

## Extension and library 0.1.0 (2026-12-12)

First release: the shared tool registry, nine SharePoint tools, the tool inspector, and the custom tools, help desk and chart explorer samples.
