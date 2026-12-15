# Chart explorer demo

A chart that you and a browser AI agent look at together. Ask for a chart and it appears on the page. Click a point and ask "why is this one so low?", and the agent knows which point you mean. It answers by changing the chart and pinning notes to it.

It stands alone: it brings its own tools, works with or without the spfx-webmcp extension, and never changes any data.

## Set up

1. Run `npm install` and `npm run build` in the repository root.
2. Upload `samples/chart-explorer/sharepoint/solution/spfx-webmcp-chart-explorer.sppkg` to the app catalog.
3. Add the **Chart explorer (WebMCP demo)** web part to a page. A full-width or one-column section works best.

It starts with twelve months of made-up coffee shop sales, so there is nothing else to prepare. Reload the page to start over.

## Two-minute demo

Make sure the agent can see the page's tools first (see below).

| Do this | What the audience sees |
|---|---|
| Click the lowest point on the line and ask "Why is this one so low?" | The agent knows which month you clicked. It breaks that month down by shop and finds that Station was closed for repairs |
| "Show me the whole year again and mark what happened." | The line comes back with numbered notes pinned to it |
| "Which product earns the most per order?" | The agent works it out from two charts |
| "Now chart one of our own lists." | The agent looks at the lists on this site and picks a chart that suits one |

The point to make: the agent and the person share one view. Neither has to describe the screen to the other.

### Claude in Chrome

Claude does not find WebMCP tools by itself yet. Switch on `chrome://flags/#enable-webmcp-testing`, restart Chrome, open the page and start with:

> This page has WebMCP tools for exploring charts. Use page JavaScript to list them with `await document.modelContext.getTools()`, and run one with `await document.modelContext.executeTool(tool, input)`. Use them for everything I ask, and answer on the chart with notes where that helps. When I say "this one", read the chart on screen to see which point I clicked.

## Tools

All four are read-only: they change what is on screen, never any data. That is why none of them asks for confirmation.

| Tool | What it does |
|---|---|
| `charts.data.describe` | Lists the data that can be charted, and the columns of one source |
| `charts.view.show` | Shows a chart and returns its figures |
| `charts.view.get` | Returns the chart on screen, including the point the user clicked |
| `charts.view.addNote` | Pins a note to a point |

The web part and its tools share one `Explorer` object (`src/webparts/chartExplorer/explorer.ts`). Handing the user's selection to the agent through `charts.view.get` is the part worth copying into your own solution.

## Good to know

- With several of these web parts on a page, the agent works with the chart the user last clicked in or moved the focus to.
- It charts lists on the current site that the signed-in user can read. Document libraries are left out.
- It reads up to 5,000 items. For a longer list, the page and the agent are both told that the figures are not the full totals.
- What the agent reads goes to the agent's provider, so choose lists accordingly.
- Dates are grouped in the browser's time zone.
- **Show table** gives the same figures without the chart, and the points can be reached and selected with the keyboard.
