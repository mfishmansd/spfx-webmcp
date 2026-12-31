import { activateOnInteraction, createToolRegistry, ToolError, ToolRegistrationError, type ToolDefinition, type ToolRegistry } from '../src';
import { FakeModelContext, FakeToolManager, flush } from './fakeModelContext';

const readTool = (overrides: Partial<ToolDefinition<{ text?: string }>> = {}): ToolDefinition<{ text?: string }> => ({
  name: 'test.echo',
  description: 'Echoes text.',
  access: 'read',
  inputSchema: {
    type: 'object',
    properties: { text: { type: 'string' } },
    additionalProperties: false
  },
  execute: ({ text }) => ({ text }),
  ...overrides
});

describe('tool registry', () => {
  let registry: ToolRegistry;
  let consoleError: jest.SpyInstance;

  beforeEach(() => {
    registry = createToolRegistry();
    consoleError = jest.spyOn(console, 'error').mockImplementation(() => undefined);
  });

  afterEach(() => {
    FakeModelContext.uninstall();
    FakeToolManager.uninstall();
    consoleError.mockRestore();
  });

  describe('registration', () => {
    it.each(['echo', '', 'test.', '.echo', 'test.echo!', 'test echo.x', `a.${'x'.repeat(127)}`])(
      'rejects the name "%s"',
      (name) => {
        expect(() => registry.register(readTool({ name }), { owner: 'a' })).toThrow(ToolRegistrationError);
      }
    );

    it('rejects a definition without an explicit access flag', () => {
      const tool = { ...readTool(), access: undefined } as unknown as ToolDefinition;
      expect(() => registry.register(tool, { owner: 'a' })).toThrow('needs access');
    });

    it('rejects a schema that is not an object schema', () => {
      const inputSchema = { type: 'string' } as unknown as ToolDefinition['inputSchema'];
      expect(() => registry.register(readTool({ inputSchema }), { owner: 'a' })).toThrow('inputSchema');
    });

    it('does not let another owner take a name', async () => {
      registry.register(readTool({ execute: () => 'first' }), { owner: 'a' });
      expect(() => registry.register(readTool(), { owner: 'b' })).toThrow('already registered by "a"');
      expect(await registry.execute('test.echo')).toEqual({ ok: true, data: 'first' });
    });

    it('restores the earlier instance when a later one from the same owner goes away', async () => {
      const first = registry.register(readTool({ execute: () => 1 }), { owner: 'a' });
      const second = registry.register(readTool({ execute: () => 2 }), { owner: 'a' });
      expect(await registry.execute('test.echo')).toMatchObject({ data: 2 });

      second.unregister();
      second.unregister();
      expect(await registry.execute('test.echo')).toMatchObject({ data: 1 });

      first.unregister();
      expect(registry.list()).toEqual([]);
    });

    it('uses the instance that was activated last', async () => {
      const first = registry.register(readTool({ execute: () => 1 }), { owner: 'a' });
      const second = registry.register(readTool({ execute: () => 2 }), { owner: 'a' });
      const third = registry.register(readTool({ execute: () => 3 }), { owner: 'a' });

      first.activate?.();
      expect(await registry.execute('test.echo')).toMatchObject({ data: 1 });
      second.activate?.();
      expect(await registry.execute('test.echo')).toMatchObject({ data: 2 });

      // Falls back to the one used before it, not to the one registered last.
      second.unregister();
      expect(await registry.execute('test.echo')).toMatchObject({ data: 1 });

      second.activate?.();
      expect(await registry.execute('test.echo')).toMatchObject({ data: 1 });
      first.unregister();
      third.unregister();
      expect(registry.list()).toEqual([]);
    });

    it('finishes a call on the instance it started on', async () => {
      let finish!: () => void;
      const started = new Promise<void>((resolve) => (finish = resolve));
      const first = registry.register(readTool({ execute: () => started.then(() => 1) }), { owner: 'a' });
      const second = registry.register(readTool({ execute: () => 2 }), { owner: 'a' });
      first.activate?.();
      const result = registry.execute('test.echo');
      second.activate?.();
      finish();
      expect(await result).toMatchObject({ data: 1 });
    });

    it('activates on a click or focus inside an element until told to stop', async () => {
      const [first, second] = [1, 2].map((value) => {
        const element = document.createElement('div');
        const button = element.appendChild(document.createElement('button'));
        const handle = registry.register(readTool({ execute: () => value }), { owner: 'a' });
        return { button, stop: activateOnInteraction(element, [handle]) };
      });
      first!.button.addEventListener('pointerdown', (event) => event.stopPropagation());
      first!.button.dispatchEvent(new Event('pointerdown', { bubbles: true }));
      expect(await registry.execute('test.echo')).toMatchObject({ data: 1 });
      second!.button.dispatchEvent(new Event('focusin', { bubbles: true }));
      expect(await registry.execute('test.echo')).toMatchObject({ data: 2 });
      first!.stop();
      first!.button.dispatchEvent(new Event('pointerdown', { bubbles: true }));
      expect(await registry.execute('test.echo')).toMatchObject({ data: 2 });
    });

    it('works with handles from an older registry, which cannot be activated', () => {
      const element = document.createElement('div');
      activateOnInteraction(element, [{ name: 'test.echo', unregister: () => undefined }]);
      expect(() => element.dispatchEvent(new Event('pointerdown'))).not.toThrow();
    });

    it('drops the earlier instance when asked to replace it', async () => {
      const leaked = registry.register(readTool({ execute: () => 1 }), { owner: 'a' });
      const current = registry.register(readTool({ execute: () => 2 }), { owner: 'a', onExisting: 'replace' });

      leaked.unregister();
      expect(await registry.execute('test.echo')).toMatchObject({ data: 2 });

      current.unregister();
      expect(await registry.execute('test.echo')).toMatchObject({ error: { code: 'TOOL_NOT_FOUND' } });
    });

    it('notifies subscribers until they unsubscribe', () => {
      const listener = jest.fn();
      const unsubscribe = registry.subscribe(listener);
      const handle = registry.register(readTool(), { owner: 'a' });
      expect(listener).toHaveBeenCalled();

      listener.mockClear();
      unsubscribe();
      handle.unregister();
      expect(listener).not.toHaveBeenCalled();
    });

    it.each([
      [false, ['[spfx-webmcp] A registry listener failed.']],
      [true, ['[spfx-webmcp] A registry listener failed.', expect.objectContaining({ message: 'boom' })]]
    ])('keeps going when a listener throws, logging the error only in debug (%s)', (debug, logged) => {
      const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);
      const later = jest.fn();
      registry.configure({ debug });
      registry.subscribe(() => {
        throw new Error('boom');
      });
      registry.subscribe(later);

      registry.register(readTool(), { owner: 'a' });
      expect(later).toHaveBeenCalled();
      expect(error).toHaveBeenCalledWith(...logged);
      error.mockRestore();
    });
  });

  describe('execution', () => {
    it.each([
      ['a wrong type', { text: 1 }, /text/],
      ['an unknown property', { other: 1 }, /other/],
      ['a non-object', 'text', /./],
      ['null', null, /./]
    ])('rejects %s before the handler runs', async (_, input, message) => {
      const execute = jest.fn();
      registry.register(readTool({ execute }), { owner: 'a' });
      expect(await registry.execute('test.echo', input)).toEqual({
        ok: false,
        error: { code: 'INVALID_INPUT', message: expect.stringMatching(message) }
      });
      expect(execute).not.toHaveBeenCalled();
    });

    it('treats omitted input as an empty object', async () => {
      registry.register(readTool({ execute: (input) => input }), { owner: 'a' });
      expect(await registry.execute('test.echo')).toEqual({ ok: true, data: {} });
    });

    it('hides unexpected exceptions from the agent and the log', async () => {
      const execute = (): never => {
        throw new Error('token=abc123');
      };
      registry.register(readTool({ execute }), { owner: 'a' });

      const result = await registry.execute('test.echo');
      expect(result).toEqual({
        ok: false,
        error: {
          code: 'INTERNAL_ERROR',
          message: 'The tool failed unexpectedly.',
          correlationId: expect.stringMatching(/^[0-9a-f]{12}$/)
        }
      });
      expect(JSON.stringify(consoleError.mock.calls)).not.toContain('abc123');
      expect(JSON.stringify(consoleError.mock.calls)).toContain((result as { error: { correlationId: string } }).error.correlationId);
    });

    it('logs the exception in debug mode', async () => {
      const error = new Error('details');
      registry.configure({ debug: true });
      registry.register(readTool({ execute: () => Promise.reject(error) }), { owner: 'a' });
      await registry.execute('test.echo');
      expect(consoleError).toHaveBeenCalledWith(expect.any(String), error);
    });

    it('passes on tool errors but redacts credentials in them', async () => {
      const execute = (): never => {
        throw new ToolError('CONFLICT', 'Rejected: Bearer abc.def and eyJhbGciOi.eyJzdWIi.c2ln');
      };
      registry.register(readTool({ execute }), { owner: 'a' });
      expect(await registry.execute('test.echo')).toEqual({
        ok: false,
        error: { code: 'CONFLICT', message: 'Rejected: [redacted] and [redacted]' }
      });
    });

    it('reports results that cannot be serialized as an internal error', async () => {
      const circular: Record<string, unknown> = {};
      circular.self = circular;
      registry.register(readTool({ execute: () => circular }), { owner: 'a' });
      expect(await registry.execute('test.echo')).toMatchObject({ error: { code: 'INTERNAL_ERROR' } });
    });

    it('does not start a call that is already cancelled', async () => {
      const execute = jest.fn();
      registry.register(readTool({ execute }), { owner: 'a' });
      const controller = new AbortController();
      controller.abort();
      const result = await registry.execute('test.echo', {}, { signal: controller.signal });
      expect(result).toMatchObject({ error: { code: 'CANCELLED' } });
      expect(execute).not.toHaveBeenCalled();
    });
  });

  describe('browser', () => {
    it('works without WebMCP', async () => {
      registry.register(readTool(), { owner: 'a' });
      expect(registry.connectBrowser()).toBe(false);
      expect(registry.list()).toMatchObject([{ name: 'test.echo', browserStatus: 'unavailable' }]);
      expect(await registry.execute('test.echo', { text: 'hi' })).toEqual({ ok: true, data: { text: 'hi' } });
    });

    it('registers with annotations, executes, and unregisters', async () => {
      const context = new FakeModelContext().install();
      const handle = registry.register(readTool(), { owner: 'a' });
      registry.register(readTool({ name: 'test.write', access: 'write', untrustedContent: false }), { owner: 'a' });
      await flush();

      expect(registry.list().map((tool) => tool.browserStatus)).toEqual(['registered', 'registered']);
      expect(context.tools.get('test.echo')!.annotations).toEqual({
        readOnlyHint: true,
        consequentialHint: false,
        untrustedContentHint: true
      });
      expect(context.tools.get('test.write')!.annotations).toEqual({
        readOnlyHint: false,
        consequentialHint: true,
        untrustedContentHint: false
      });

      const echo = context.tools.get('test.echo')!;
      expect(await echo.execute({ text: 'hi' })).toEqual({ ok: true, data: { text: 'hi' } });
      expect(await echo.execute({ text: 1 })).toMatchObject({ ok: false, error: { code: 'INVALID_INPUT' } });

      handle.unregister();
      expect(Array.from(context.tools.keys())).toEqual(['test.write']);
    });

    it('keeps the browser registration when a stacked instance goes away', async () => {
      const context = new FakeModelContext().install();
      registry.register(readTool({ execute: () => 1 }), { owner: 'a' });
      registry.register(readTool({ execute: () => 2 }), { owner: 'a' }).unregister();
      await flush();
      expect(registry.list()).toMatchObject([{ browserStatus: 'registered' }]);
      expect(await context.tools.get('test.echo')!.execute({})).toEqual({ ok: true, data: 1 });
    });

    it('tells the browser about an activated instance only when its tool looks different', async () => {
      const context = new FakeModelContext().install();
      const registerTool = jest.spyOn(context, 'registerTool');
      const first = registry.register(readTool({ execute: () => 1 }), { owner: 'a' });
      const second = registry.register(readTool({ execute: () => 2 }), { owner: 'a' });
      const other = registry.register(readTool({ description: 'Other.', execute: () => 3 }), { owner: 'a' });
      await flush();

      second.activate?.();
      await flush();
      registerTool.mockClear();
      first.activate?.();
      await flush();
      expect(registerTool).not.toHaveBeenCalled();
      expect(JSON.parse(JSON.stringify(await context.tools.get('test.echo')!.execute({})))).toMatchObject({ data: 1 });

      other.activate?.();
      await flush();
      expect(registerTool).toHaveBeenCalledTimes(1);
      expect(registry.list()).toMatchObject([{ description: 'Other.', browserStatus: 'registered' }]);
    });

    it('reports a name that something else on the page already registered', async () => {
      const context = new FakeModelContext().install();
      await context.registerTool(
        { name: 'test.echo', annotations: {}, execute: async () => undefined },
        { signal: new AbortController().signal }
      );
      registry.register(readTool(), { owner: 'a' });
      await flush();
      expect(registry.list()).toMatchObject([{ browserStatus: 'failed' }]);
    });

    it('registers existing tools when WebMCP appears later', async () => {
      registry.register(readTool(), { owner: 'a' });
      const context = new FakeModelContext().install();
      expect(registry.connectBrowser()).toBe(true);
      await flush();
      expect(context.tools.has('test.echo')).toBe(true);

      expect(registry.connectBrowser()).toBe(true);
      await flush();
      expect(registry.list()).toMatchObject([{ browserStatus: 'registered' }]);
    });

    it('registers with window.toolManager when the browser has it', async () => {
      const context = new FakeModelContext().install();
      const manager = new FakeToolManager().install();
      const handle = registry.register(readTool(), { owner: 'a' });
      registry.register(readTool({ name: 'test.write', access: 'write', untrustedContent: false }), { owner: 'a' });
      await flush();

      expect(registry.list().map((tool) => tool.browserStatus)).toEqual(['registered', 'registered']);
      expect(context.tools.size).toBe(0);

      const echo = manager.tools.get('test.echo')!;
      expect(echo.naturalLanguageProperties).toMatchObject({
        description: readTool().description,
        inputSchema: readTool().inputSchema,
        outputSchema: { type: 'object', required: ['ok'] },
        annotations: { effectHint: 'none', outputTrustHint: 'untrusted', audienceHint: 'user' }
      });
      expect(manager.tools.get('test.write')!.naturalLanguageProperties.annotations).toEqual({
        effectHint: 'consequential',
        outputTrustHint: 'trusted',
        audienceHint: 'user'
      });
      expect(await echo.execute({ text: 'hi' })).toEqual({ ok: true, data: { text: 'hi' } });

      handle.unregister();
      expect(Array.from(manager.tools.keys())).toEqual(['test.write']);
    });

    it('also passes the signal as an option, where the specification had it until 2026-12-29', async () => {
      const manager = new FakeToolManager().install();
      const registerTool = jest.spyOn(manager, 'registerTool');
      registry.register(readTool(), { owner: 'a' });
      await flush();
      const [tool, options] = registerTool.mock.calls[0] as unknown as [{ signal: AbortSignal }, { signal: AbortSignal }];
      expect(options.signal).toBe(tool.signal);
    });

    it('works with window.toolManager alone', async () => {
      const manager = new FakeToolManager().install();
      registry.register(readTool(), { owner: 'a' });
      expect(registry.connectBrowser()).toBe(true);
      await flush();
      expect(registry.list()).toMatchObject([{ browserStatus: 'registered' }]);
      expect(manager.tools.has('test.echo')).toBe(true);
    });

    it('falls back to document.modelContext when window.toolManager refuses the tool', async () => {
      const context = new FakeModelContext().install();
      const manager = new FakeToolManager().install();
      jest.spyOn(manager, 'registerTool').mockRejectedValue(new TypeError('Unknown shape'));
      registry.register(readTool(), { owner: 'a' });
      await flush();
      expect(registry.list()).toMatchObject([{ browserStatus: 'registered' }]);
      expect(context.tools.has('test.echo')).toBe(true);
    });
  });
});

describe('getToolRegistry', () => {
  it('shares one registry and recognizes errors across separately bundled copies', async () => {
    let first!: typeof import('../src');
    let second!: typeof import('../src');
    // `require`, because `isolateModules` needs a synchronous load.
    /* eslint-disable @typescript-eslint/no-require-imports */
    jest.isolateModules(() => (first = require('../src')));
    jest.isolateModules(() => (second = require('../src')));
    /* eslint-enable @typescript-eslint/no-require-imports */
    expect(first.getToolRegistry).not.toBe(second.getToolRegistry);
    expect(first.getToolRegistry()).toBe(second.getToolRegistry());

    const execute = (): never => {
      throw new second.ToolError('NOT_FOUND', 'No such list.');
    };
    first.getToolRegistry().register(readTool({ execute }), { owner: 'a' });
    expect(await second.getToolRegistry().execute('test.echo')).toEqual({
      ok: false,
      error: { code: 'NOT_FOUND', message: 'No such list.' }
    });
  });
});
