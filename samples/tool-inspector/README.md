# WebMCP tool inspector

A web part for developers. It lists every tool registered on the page, by any solution, and runs them with input you type. Use it to check that your tools register, see exactly what an agent would see, and try them without an agent.

It works in any browser, with or without WebMCP switched on, because it reads the shared registry rather than the browser.

## Set up

1. Run `npm install` and `npm run build` in the repository root.
2. Upload `samples/tool-inspector/sharepoint/solution/spfx-webmcp-tool-inspector.sppkg` to the app catalog.
3. Add the **WebMCP tool inspector** web part to a page, ideally next to the web parts whose tools you are testing.

## What it shows

- Every tool on the page, with its description and the solution that added it.
- Its input schema, and an example input made from that schema to start from.
- Whether browser agents can see it: offered, still registering, not offered because the browser has no WebMCP, or rejected by the browser, usually because another tool has the name.

## Running a tool

Pick a tool, edit the JSON input and choose **Run tool**. The result appears exactly as an agent receives it, as `{ ok: true, data }` or `{ ok: false, error }`, with how long it took.

Input goes through the same checks as an agent's: it is validated against the schema, and write tools ask for confirmation first. Running a write tool here really changes SharePoint, so use a development site.
