import { createToolRegistry, type ConfirmationProvider, type ConfirmationRequest, type ToolDefinition, type ToolRegistry } from '../src';

describe('write confirmation', () => {
  let registry: ToolRegistry;
  let execute: jest.Mock;

  const writeTool = (overrides: Partial<ToolDefinition> = {}): ToolDefinition => ({
    name: 'test.write',
    title: 'Write',
    description: 'Writes.',
    access: 'write',
    inputSchema: { type: 'object', properties: { value: { type: 'string' } }, additionalProperties: false },
    execute,
    ...overrides
  });

  const provide = (confirm: ConfirmationProvider['confirm']): jest.Mock => {
    const mock = jest.fn(confirm);
    registry.addConfirmationProvider({ confirm: mock });
    return mock;
  };

  beforeEach(() => {
    registry = createToolRegistry();
    execute = jest.fn().mockResolvedValue('done');
  });

  it('refuses to run when the page cannot ask the user', async () => {
    registry.register(writeTool(), { owner: 'a' });
    expect(await registry.execute('test.write')).toMatchObject({ error: { code: 'CONFIRMATION_UNAVAILABLE' } });
    expect(execute).not.toHaveBeenCalled();
  });

  it('runs once the user agrees, showing the input', async () => {
    const confirm = provide(async () => true);
    registry.register(writeTool(), { owner: 'a' });
    expect(await registry.execute('test.write', { value: 'x' })).toEqual({ ok: true, data: 'done' });
    expect(confirm.mock.calls[0][0]).toMatchObject({
      toolName: 'test.write',
      toolTitle: 'Write',
      details: [{ label: 'value', value: 'x' }]
    });
  });

  it.each([false, undefined, 'yes'])('does not run when the answer is %p', async (answer) => {
    provide(async () => answer as boolean);
    registry.register(writeTool(), { owner: 'a' });
    expect(await registry.execute('test.write')).toMatchObject({ error: { code: 'USER_DECLINED' } });
    expect(execute).not.toHaveBeenCalled();
  });

  it('does not ask for read tools, invalid input, or when turned off', async () => {
    const confirm = provide(async () => true);
    registry.register(writeTool({ name: 'test.read', access: 'read' }), { owner: 'a' });
    registry.register(writeTool(), { owner: 'a' });

    await registry.execute('test.read');
    await registry.execute('test.write', { value: 1 });
    registry.configure({ confirmWrites: false });
    await registry.execute('test.write');

    expect(confirm).not.toHaveBeenCalled();
    expect(execute).toHaveBeenCalledTimes(2);
  });

  it('runs exactly what was confirmed', async () => {
    const input = { value: 'shown' };
    provide(async () => {
      input.value = 'changed';
      return true;
    });
    registry.register(writeTool(), { owner: 'a' });
    await registry.execute('test.write', input);
    expect(execute).toHaveBeenCalledWith({ value: 'shown' }, expect.anything());
  });

  it('uses the resolved input and summary from prepare', async () => {
    const confirm = provide(async () => true);
    registry.register(
      writeTool({
        prepare: () => ({ input: { value: 'resolved' }, summary: 'Change X', details: [{ label: 'Page', value: 'X' }] })
      }),
      { owner: 'a' }
    );
    await registry.execute('test.write', {});
    expect(confirm.mock.calls[0][0]).toMatchObject({ summary: 'Change X', details: [{ label: 'Page', value: 'X' }] });
    expect(execute).toHaveBeenCalledWith({ value: 'resolved' }, expect.anything());
  });

  it('gives up after the timeout and closes the prompt', async () => {
    let request!: ConfirmationRequest;
    provide((value) => {
      request = value;
      return new Promise(() => undefined);
    });
    registry.configure({ confirmationTimeoutMs: 10 });
    registry.register(writeTool(), { owner: 'a' });
    expect(await registry.execute('test.write')).toMatchObject({ error: { code: 'CONFIRMATION_TIMEOUT' } });
    expect(request.signal.aborted).toBe(true);
    expect(execute).not.toHaveBeenCalled();
  });

  it('closes the prompt when the agent cancels', async () => {
    const controller = new AbortController();
    let request!: ConfirmationRequest;
    provide((value) => {
      request = value;
      controller.abort();
      return new Promise(() => undefined);
    });
    registry.register(writeTool(), { owner: 'a' });
    const result = await registry.execute('test.write', {}, { signal: controller.signal });
    expect(result).toMatchObject({ error: { code: 'CANCELLED' } });
    expect(request.signal.aborted).toBe(true);
    expect(execute).not.toHaveBeenCalled();
  });

  it('does not run if the tool was removed while the user was deciding', async () => {
    const handle = registry.register(writeTool(), { owner: 'a' });
    provide(async () => {
      handle.unregister();
      return true;
    });
    expect(await registry.execute('test.write')).toMatchObject({ error: { code: 'TOOL_NOT_FOUND' } });
    expect(execute).not.toHaveBeenCalled();
  });

  it('falls back to the previous provider when one is removed', async () => {
    const first = provide(async () => true);
    const second = jest.fn(async () => true);
    const remove = registry.addConfirmationProvider({ confirm: second });
    registry.register(writeTool(), { owner: 'a' });

    await registry.execute('test.write');
    expect(second).toHaveBeenCalledTimes(1);

    remove();
    await registry.execute('test.write');
    expect(first).toHaveBeenCalledTimes(1);
  });

  it('rejects a timeout that would disable the prompt', () => {
    expect(() => registry.configure({ confirmationTimeoutMs: 0 })).toThrow(RangeError);
  });
});
