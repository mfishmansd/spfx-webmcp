import * as React from 'react';
import { Dropdown, MessageBar, MessageBarType, PrimaryButton, Stack, Text, TextField } from '@fluentui/react';
import { isWebMcpAvailable, type BrowserStatus, type ToolInfo, type ToolRegistry, type ToolResult } from 'spfx-webmcp';
import { createExampleInput } from './exampleInput';

const STATUS_LABELS: Readonly<Record<BrowserStatus, string>> = {
  unavailable: 'Not offered: this browser has no WebMCP',
  pending: 'Registering',
  registered: 'Offered to browser agents',
  failed: 'Rejected by the browser, possibly because the name is in use'
};

const codeStyle: React.CSSProperties = { overflow: 'auto', maxHeight: 400, whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' };

function useTools(registry: ToolRegistry): ToolInfo[] {
  const [tools, setTools] = React.useState(() => registry.list());
  React.useEffect(() => {
    const update = (): void => setTools(registry.list());
    // Catch anything registered between the first render and this effect.
    update();
    return registry.subscribe(update);
  }, [registry]);
  return tools;
}

export function ToolInspector({ registry }: { readonly registry: ToolRegistry }): React.ReactElement {
  const tools = useTools(registry);
  const [selectedName, setSelectedName] = React.useState<string | undefined>();
  const selected = tools.find((tool) => tool.name === selectedName) ?? tools[0];

  return (
    <Stack tokens={{ childrenGap: 12 }}>
      <Text variant="xLarge" as="h2">
        WebMCP tools
      </Text>
      {!isWebMcpAvailable() && (
        <MessageBar messageBarType={MessageBarType.info}>
          This browser does not offer WebMCP on this page. You can still run the tools here.
        </MessageBar>
      )}
      {selected ? (
        <>
          <Dropdown
            label={`Tool (${tools.length} registered)`}
            selectedKey={selected.name}
            options={tools.map((tool) => ({ key: tool.name, text: `${tool.name} (${tool.access})` }))}
            onChange={(_, option) => setSelectedName(option?.key as string)}
          />
          <ToolPanel key={selected.name} registry={registry} tool={selected} />
        </>
      ) : (
        <Text>No tools are registered on this page.</Text>
      )}
    </Stack>
  );
}

function ToolPanel({ registry, tool }: { readonly registry: ToolRegistry; readonly tool: ToolInfo }): React.ReactElement {
  const [input, setInput] = React.useState(() => createExampleInput(tool.inputSchema));
  const [inputError, setInputError] = React.useState<string | undefined>();
  const [isRunning, setIsRunning] = React.useState(false);
  const [outcome, setOutcome] = React.useState<{ result: ToolResult; milliseconds: number } | undefined>();

  const run = async (): Promise<void> => {
    let parsed: unknown;
    try {
      parsed = JSON.parse(input);
    } catch (error) {
      // The browser's own wording differs between browsers and versions, so lead with a stable explanation.
      setInputError(`Not valid JSON: ${(error as Error).message}`);
      return;
    }
    setInputError(undefined);
    setOutcome(undefined);
    setIsRunning(true);
    const startedAt = performance.now();
    const result = await registry.execute(tool.name, parsed);
    setOutcome({ result, milliseconds: Math.round(performance.now() - startedAt) });
    setIsRunning(false);
  };

  return (
    <Stack tokens={{ childrenGap: 12 }}>
      <Text>{tool.description}</Text>
      <Text>
        Added by {tool.owner}. {STATUS_LABELS[tool.browserStatus]}
      </Text>
      <details>
        <summary>Input schema</summary>
        <pre style={codeStyle}>{JSON.stringify(tool.inputSchema, undefined, 2)}</pre>
      </details>
      <TextField
        label="Input (JSON)"
        multiline
        autoAdjustHeight
        rows={6}
        value={input}
        errorMessage={inputError}
        onChange={(_, value) => setInput(value ?? '')}
      />
      <PrimaryButton
        text={isRunning ? 'Running…' : 'Run tool'}
        disabled={isRunning}
        onClick={() => {
          run().catch(() => undefined);
        }}
        styles={{ root: { alignSelf: 'flex-start' } }}
      />
      {outcome && (
        <div role="status">
          <MessageBar messageBarType={outcome.result.ok ? MessageBarType.success : MessageBarType.error}>
            {outcome.result.ok ? 'Succeeded' : `Failed: ${outcome.result.error.code}`} in {outcome.milliseconds} ms
          </MessageBar>
          <pre style={codeStyle}>{JSON.stringify(outcome.result, undefined, 2)}</pre>
        </div>
      )}
    </Stack>
  );
}
