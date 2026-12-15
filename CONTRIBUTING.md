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

To try a change on SharePoint, upload the built `.sppkg` to the app catalog of a **development tenant**. See [Build](README.md#build) for where each package ends up.

## Pull requests

- Keep each pull request to one change, and add or update tests for it.
- `npm test` must pass. CI runs the build and tests on Node 22 and 24.
- Update the README when behavior or settings change.

### Adding a tool to the extension

- Put it in `packages/extension/src/tools/`, wrap it in `defineTool` so SharePoint errors are translated, add it to `index.ts`, and use a name in the `sp.` namespace.
- Give it a strict `inputSchema` with `additionalProperties: false` and a description an agent can act on.
- Write tools set `access: 'write'`, are off by default, and need a `prepare` step that describes the exact change for the confirmation dialog.
- Throw `ToolError` with a clear message for problems the agent should know about. Never return raw SharePoint responses or exceptions.

## Security issues

Do not open a public issue. Use GitHub's **Report a vulnerability** on the Security tab of this repository.
