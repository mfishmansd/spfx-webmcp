# Contributing

Thanks for helping. Issues and pull requests are welcome, especially:

- Reports from agents and browsers not yet listed in the README, with the browser version and what happened
- New SharePoint tools for the extension
- Fixes after changes to the WebMCP draft, which change often

## Set up

Requires Node.js 22.14+, 24 or 26.

```bash
npm install
npm run build
npm test
```

`npm run test:browser` checks the library against WebMCP in your installed Chrome. Build the library first. CI also runs it every week, to catch changes in Chrome.

To try a change on SharePoint, upload the built `.sppkg` to the app catalog of a **development tenant**. See [Build](README.md#build) for where each package ends up.

## Pull requests

- Keep each pull request to one change, and add or update tests for it.
- `npm test` must pass. CI runs the build and tests on Node 22 and 24.
- Update the README when behavior or settings change.

### Adding a tool to the extension

- Put it in `packages/extension/src/tools/`, wrap it in `defineTool` so SharePoint errors are translated, add it to `index.ts`, and use a name in the `sp.` namespace.
- Give it a strict `inputSchema` with `additionalProperties: false` and a description an agent can act on.
- Write tools set `access: 'write'`, are off by default, and need a `prepare` step that describes the exact change for the confirmation dialog.
- Import only types from PnPjs. Anything needed at run time goes in `src/sharepoint/pnp.ts`, which loads when a tool first runs.
- Throw `ToolError` with a clear message for problems the agent should know about. Never return raw SharePoint responses or exceptions.

## Releasing the library

The extension and samples pin the exact library version. When you change the version in `packages/core/package.json`, change their `spfx-webmcp` dependency to match and run `npm install`. Otherwise npm installs the published version from the registry instead of linking your local copy, and the build silently uses old code.

## Security issues

Do not open a public issue. See [SECURITY.md](SECURITY.md) for how to report one privately.
