import * as React from 'react';
import { act, fireEvent, render, screen } from '@testing-library/react';
import { createToolRegistry, type ToolDefinition, type ToolRegistry } from 'spfx-webmcp';
import { createExampleInput } from '../src/webparts/toolInspector/exampleInput';
import { ToolInspector } from '../src/webparts/toolInspector/ToolInspector';

const echo: ToolDefinition<{ text: string }> = {
  name: 'test.echo',
  description: 'Echoes text.',
  access: 'read',
  inputSchema: { type: 'object', properties: { text: { type: 'string' } }, required: ['text'] },
  execute: ({ text }) => ({ echoed: text })
};

describe('ToolInspector', () => {
  let registry: ToolRegistry;

  beforeEach(() => {
    registry = createToolRegistry();
  });

  it('follows tools as they come and go', () => {
    render(<ToolInspector registry={registry} />);
    expect(screen.getByText(/No tools are registered/)).toBeTruthy();

    let handle!: ReturnType<ToolRegistry['register']>;
    act(() => {
      handle = registry.register(echo, { owner: 'sample' });
    });
    expect(screen.getByText('Echoes text.')).toBeTruthy();
    expect(screen.getByText(/Added by sample/)).toBeTruthy();

    act(() => handle.unregister());
    expect(screen.getByText(/No tools are registered/)).toBeTruthy();
  });

  it('runs a tool with the entered JSON', async () => {
    registry.register(echo, { owner: 'sample' });
    render(<ToolInspector registry={registry} />);
    fireEvent.change(screen.getByLabelText('Input (JSON)'), { target: { value: '{"text":"hello"}' } });
    fireEvent.click(screen.getByText('Run tool'));
    expect(await screen.findByText(/"echoed": "hello"/)).toBeTruthy();
  });

  it('reports JSON mistakes without running the tool', async () => {
    const execute = jest.fn();
    registry.register({ ...echo, execute }, { owner: 'sample' });
    render(<ToolInspector registry={registry} />);
    fireEvent.change(screen.getByLabelText('Input (JSON)'), { target: { value: '{' } });
    fireEvent.click(screen.getByText('Run tool'));
    // Fluent UI shows field errors after a short delay.
    expect(await screen.findByText(/in JSON at position/)).toBeTruthy();
    expect(execute).not.toHaveBeenCalled();
  });
});

describe('createExampleInput', () => {
  it('fills in required properties only', () => {
    const schema = {
      type: 'object' as const,
      properties: {
        mode: { enum: ['site', 'list'] },
        id: { type: 'integer', minimum: 1 },
        values: { type: 'object' },
        optional: { type: 'string' }
      },
      required: ['mode', 'id', 'values']
    };
    expect(JSON.parse(createExampleInput(schema))).toEqual({ mode: 'site', id: 1, values: {} });
  });
});
