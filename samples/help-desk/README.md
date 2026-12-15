# Help desk demo

A request board that people and browser AI agents use together. Ask an agent about the requests and the matching cards light up. Ask it to log or change one, choose **Allow**, and the board updates in front of you.

It stands alone: it brings its own tools and confirmation dialog, and works with or without the spfx-webmcp extension.

## Set up

1. Run `npm install` and `npm run build` in the repository root.
2. Upload `samples/help-desk/sharepoint/solution/spfx-webmcp-help-desk.sppkg` to the app catalog.
3. Add the **Help desk (WebMCP demo)** web part to a page on a test site. A full-width or one-column section works best.
4. Choose **Set up demo**. You need to be able to create lists on the site, so a site owner should do this.

Setup creates a list called **Help Desk Demo** with eight made-up requests. To remove everything, delete that list.

## Two-minute demo

Before you start, choose **Reset demo** and make sure the agent can see the page's tools (see below).

| Say this to the agent | What the audience sees |
|---|---|
| "Which urgent requests has nobody picked up?" | Two cards light up and the rest fade |
| "The projector in room 204 won't turn on. Has anyone reported it? If not, log it." | The agent looks for duplicates, then a dialog shows exactly what it wants to add. Choose **Allow** and the card appears |
| "Assign it to me and start it." | The dialog shows before and after. Choose **Allow** and the card moves to *In progress* |
| "Mark the leak in the kitchen as done." | Choose **Cancel**. Nothing changes, and the agent is told you declined |
| "Write my manager a short summary of this week." | The agent writes it from live figures |

The point to make: the page describes what it can do, so the agent does not have to guess from what is on the screen. It works as the signed-in user and asks before it changes anything.

### Claude in Chrome

Claude does not find WebMCP tools by itself yet. Switch on `chrome://flags/#enable-webmcp-testing`, restart Chrome, open the page and start with:

> This page has WebMCP tools for a help desk. Use page JavaScript to list them with `await document.modelContext.getTools()`, and run one with `await document.modelContext.executeTool(tool, input)`. Use them for everything I ask. When a confirmation dialog appears, leave it for me.

## Tools

| Tool | Access | What it does |
|---|---|---|
| `helpdesk.requests.find` | Read | Finds requests by words, status, priority or assignee, and highlights them |
| `helpdesk.requests.summary` | Read | Figures for the last days, and what needs attention |
| `helpdesk.requests.create` | **Write** | Adds a request |
| `helpdesk.requests.update` | **Write** | Changes the status, priority or assignee of a request |

The web part and its tools share one `Board` object (`src/webparts/helpDesk/board.ts`). That is why the page follows along, and it is the part worth copying into your own solution.

## Good to know

- If someone else changes a request first, your change is refused rather than overwriting theirs. Choose **Refresh** and try again.
- **Reset demo** moves every request in the list to the recycle bin, including ones you added, and adds the original eight again.
- The demo only touches a list it created. If the site already has a different list called Help Desk Demo, it stops.
- Assignees are plain text, so the made-up people do not need accounts.
- The buttons on the cards are for people, so they do not ask for confirmation.
