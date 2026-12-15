# Team contacts: the smallest custom tool

The minimal example of a web part that offers its own tool. It shows the people on the current site, and registers `contacts.team.list` so an agent can ask for the same list.

Start here when you add tools to your own solution. The whole pattern is in two files.

## Set up

1. Run `npm install` and `npm run build` in the repository root.
2. Upload `samples/webpart-custom-tools/sharepoint/solution/spfx-webmcp-sample-custom-tools.sppkg` to the app catalog.
3. Add the **Team contacts (WebMCP sample)** web part to a page.

To try the tool without an agent, add the [tool inspector](../tool-inspector) to the same page.

## The pattern

| File | What it shows |
|---|---|
| [contactsTool.ts](src/webparts/teamContacts/contactsTool.ts) | A read tool: a namespaced name, a strict input schema, and an `execute` that uses the same data function as the web part, so people and agents get the same answer |
| [TeamContactsWebPart.ts](src/webparts/teamContacts/TeamContactsWebPart.ts) | Registering in `onInit` with the web part's id as owner, and unregistering in `onDispose`. If another solution already uses the name, the web part still works without its tool |

The tool needs no extension and no settings. It runs as the signed-in user, so it can only return people that user can see.

For write tools, confirmation and a page that reacts to the agent, see the [help desk demo](../help-desk).
