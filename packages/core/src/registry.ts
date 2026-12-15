import { BrowserMirror, isWebMcpAvailable } from './browser';
import { isToolError, redactSecrets, ToolError, ToolRegistrationError } from './errors';
import { compileSchema, type InputValidator } from './schema';
import type {
  BrowserStatus,
  ConfirmationDetail,
  ConfirmationProvider,
  PreparedCall,
  RegisterOptions,
  RegistryConfiguration,
  ToolDefinition,
  ToolExecutionContext,
  ToolFailure,
  ToolHandle,
  ToolInfo,
  ToolRegistry,
  ToolResult
} from './types';

const NAME_PATTERN = /^[A-Za-z0-9_-]+(\.[A-Za-z0-9_-]+)+$/;
const MAX_NAME_LENGTH = 128;

interface Registration {
  readonly tool: ToolDefinition<unknown>;
  readonly owner: string;
  readonly validate: InputValidator;
}

class Registry implements ToolRegistry {
  public readonly contractVersion = 1 as const;

  /** Registrations per name, all from one owner. The last one is active. */
  private readonly _registrations = new Map<string, Registration[]>();
  private readonly _browserStatus = new Map<string, BrowserStatus>();
  private readonly _listeners = new Set<() => void>();
  private readonly _confirmationProviders: ConfirmationProvider[] = [];
  private readonly _mirror: BrowserMirror;
  private _configuration: RegistryConfiguration = {
    confirmWrites: true,
    confirmationTimeoutMs: 120_000,
    debug: false
  };

  public constructor() {
    this._mirror = new BrowserMirror(
      (name, input, signal) => this.execute(name, input, { signal }),
      (name, status) => {
        this._browserStatus.set(name, status);
        this._notify();
      }
    );
  }

  public register<TInput>(tool: ToolDefinition<TInput>, options: RegisterOptions): ToolHandle {
    const { name } = tool;
    assertDefinition(tool as ToolDefinition<unknown>, options);

    const registration: Registration = {
      tool: tool as ToolDefinition<unknown>,
      owner: options.owner,
      validate: compileSchema(name, tool.inputSchema)
    };

    const existing = this._registrations.get(name) ?? [];
    const conflict = existing.find((entry) => entry.owner !== options.owner);
    if (conflict) {
      throw new ToolRegistrationError(`Tool "${name}" is already registered by "${conflict.owner}".`);
    }

    this._registrations.set(
      name,
      options.onExisting === 'replace' ? [registration] : [...existing, registration]
    );
    this._activate(name);

    return {
      name,
      unregister: () => this._unregister(name, registration),
      activate: () => this._moveToTop(name, registration)
    };
  }

  public list(): ToolInfo[] {
    return Array.from(this._registrations.keys())
      .sort()
      .map((name) => {
        const { tool, owner } = this._active(name)!;
        return {
          name,
          title: tool.title,
          description: tool.description,
          inputSchema: tool.inputSchema,
          access: tool.access,
          owner,
          browserStatus: this._browserStatus.get(name) ?? 'unavailable'
        };
      });
  }

  public async execute(
    name: string,
    input: unknown = {},
    options: { signal?: AbortSignal } = {}
  ): Promise<ToolResult> {
    const signal = options.signal ?? new AbortController().signal;
    try {
      return { ok: true, data: await this._run(name, input, { signal }) };
    } catch (error) {
      return this._toFailure(name, error, signal);
    }
  }

  public subscribe(listener: () => void): () => void {
    // Wrapped so that subscribing the same function twice gives two independent subscriptions.
    const entry = (): void => listener();
    this._listeners.add(entry);
    return () => {
      this._listeners.delete(entry);
    };
  }

  public configure(configuration: Partial<RegistryConfiguration>): void {
    const { confirmWrites, confirmationTimeoutMs, debug } = configuration;
    if (
      confirmationTimeoutMs !== undefined &&
      !(Number.isFinite(confirmationTimeoutMs) && confirmationTimeoutMs > 0)
    ) {
      throw new RangeError('confirmationTimeoutMs must be a positive number.');
    }
    this._configuration = {
      confirmWrites: confirmWrites ?? this._configuration.confirmWrites,
      confirmationTimeoutMs: confirmationTimeoutMs ?? this._configuration.confirmationTimeoutMs,
      debug: debug ?? this._configuration.debug
    };
  }

  public addConfirmationProvider(provider: ConfirmationProvider): () => void {
    this._confirmationProviders.push(provider);
    return () => {
      const index = this._confirmationProviders.indexOf(provider);
      if (index >= 0) {
        this._confirmationProviders.splice(index, 1);
      }
    };
  }

  public connectBrowser(): boolean {
    if (!isWebMcpAvailable()) {
      return false;
    }
    for (const name of Array.from(this._registrations.keys())) {
      const status = this._browserStatus.get(name);
      if (status !== 'registered' && status !== 'pending') {
        this._activate(name);
      }
    }
    return true;
  }

  private _active(name: string): Registration | undefined {
    const registrations = this._registrations.get(name);
    return registrations?.[registrations.length - 1];
  }

  private _activate(name: string): void {
    const { tool } = this._active(name)!;
    this._mirror.add({
      name,
      title: tool.title,
      description: tool.description,
      inputSchema: tool.inputSchema,
      readOnly: tool.access === 'read',
      untrustedContent: tool.untrustedContent !== false
    });
  }

  private _moveToTop(name: string, registration: Registration): void {
    const existing = this._registrations.get(name);
    const previous = this._active(name);
    if (!existing?.includes(registration) || !previous || previous === registration) {
      return;
    }
    this._registrations.set(name, [...existing.filter((entry) => entry !== registration), registration]);
    // The browser calls tools by name, so it only needs to hear about it when the tool looks different.
    if (describeTool(previous.tool) !== describeTool(registration.tool)) {
      this._activate(name);
    }
  }

  private _unregister(name: string, registration: Registration): void {
    const existing = this._registrations.get(name);
    if (!existing?.includes(registration)) {
      return;
    }

    const wasActive = this._active(name) === registration;
    const remaining = existing.filter((entry) => entry !== registration);
    if (remaining.length > 0) {
      this._registrations.set(name, remaining);
      if (wasActive) {
        this._activate(name);
      }
      return;
    }

    this._registrations.delete(name);
    this._browserStatus.delete(name);
    this._mirror.remove(name);
    this._notify();
  }

  private async _run(name: string, input: unknown, context: ToolExecutionContext): Promise<unknown> {
    const registration = this._active(name);
    if (!registration) {
      throw new ToolError('TOOL_NOT_FOUND', `There is no tool named "${String(name)}" on this page.`);
    }
    const { tool, validate } = registration;

    // Work on a copy so the caller cannot change the input after it was validated and confirmed.
    let toolInput = cloneInput(input);
    const problems = validate(toolInput);
    if (problems) {
      throw new ToolError('INVALID_INPUT', problems);
    }
    throwIfAborted(context.signal);

    if (tool.access === 'write') {
      const prepared = await tool.prepare?.(toolInput, context);
      if (prepared) {
        toolInput = prepared.input;
      }
      throwIfAborted(context.signal);

      if (this._configuration.confirmWrites) {
        await this._confirm(tool, toolInput, prepared, context.signal);
      }

      // The component may have been disposed while the user was deciding.
      if (!this._registrations.get(name)?.includes(registration)) {
        throw new ToolError('TOOL_NOT_FOUND', `The tool "${name}" was removed before it could run.`);
      }
    }

    return toJsonValue(await tool.execute(toolInput, context));
  }

  private async _confirm(
    tool: ToolDefinition<unknown>,
    input: unknown,
    prepared: PreparedCall<unknown> | undefined,
    signal: AbortSignal
  ): Promise<void> {
    const provider = this._confirmationProviders[this._confirmationProviders.length - 1];
    if (!provider) {
      throw new ToolError(
        'CONFIRMATION_UNAVAILABLE',
        'This tool changes data and needs confirmation, but the page has no way to ask the user.'
      );
    }

    const prompt = new AbortController();
    let timer: ReturnType<typeof setTimeout> | undefined;
    let onAbort: (() => void) | undefined;

    // Set up before asking, so a cancellation that arrives while the prompt opens is not missed.
    const interrupted = new Promise<never>((_resolve, reject) => {
      timer = setTimeout(
        () => reject(new ToolError('CONFIRMATION_TIMEOUT', 'The user did not respond. Nothing was changed.')),
        this._configuration.confirmationTimeoutMs
      );
      onAbort = () => reject(cancelled());
      signal.addEventListener('abort', onAbort);
    });
    interrupted.catch(() => undefined);

    try {
      // Raced, so a provider that ignores the signal cannot leave the call hanging.
      const confirmed = await Promise.race([
        provider.confirm({
          toolName: tool.name,
          toolTitle: tool.title ?? tool.name,
          summary: prepared?.summary ?? tool.description,
          details: prepared?.details ?? describeInput(input),
          signal: prompt.signal
        }),
        interrupted
      ]);
      throwIfAborted(signal);
      if (confirmed !== true) {
        throw new ToolError('USER_DECLINED', 'The user declined. Nothing was changed.');
      }
    } finally {
      clearTimeout(timer);
      if (onAbort) {
        signal.removeEventListener('abort', onAbort);
      }
      prompt.abort();
    }
  }

  private _toFailure(name: string, error: unknown, signal: AbortSignal): ToolFailure {
    if (isToolError(error)) {
      return { ok: false, error: { code: error.code, message: redactSecrets(error.message) } };
    }
    if (signal.aborted) {
      return {
        ok: false,
        error: {
          code: 'CANCELLED',
          message: 'The call was cancelled while running. Check the current state before retrying.'
        }
      };
    }

    const correlationId = createCorrelationId();
    // The exception can hold response bodies or tokens, so it stays out of the log unless asked for.
    console.error(
      `[spfx-webmcp] Tool "${name}" failed (${correlationId}).`,
      ...(this._configuration.debug ? [error] : [])
    );
    return {
      ok: false,
      error: { code: 'INTERNAL_ERROR', message: 'The tool failed unexpectedly.', correlationId }
    };
  }

  private _notify(): void {
    for (const listener of Array.from(this._listeners)) {
      try {
        listener();
      } catch (error) {
        // Listeners belong to page code, but the exception can still hold data, so it is logged only when asked for.
        console.error('[spfx-webmcp] A registry listener failed.', ...(this._configuration.debug ? [error] : []));
      }
    }
  }
}

function assertDefinition(tool: ToolDefinition<unknown>, options: RegisterOptions): void {
  const { name } = tool;
  if (typeof name !== 'string' || name.length > MAX_NAME_LENGTH || !NAME_PATTERN.test(name)) {
    throw new ToolRegistrationError(
      `"${String(name)}" is not a valid tool name. Use a namespaced name such as "contacts.team.list".`
    );
  }
  if (typeof tool.description !== 'string' || !tool.description.trim()) {
    throw new ToolRegistrationError(`Tool "${name}" needs a description.`);
  }
  // Checked at run time because a missing flag must not let a write tool skip confirmation.
  if (tool.access !== 'read' && tool.access !== 'write') {
    throw new ToolRegistrationError(`Tool "${name}" needs access "read" or "write".`);
  }
  if (typeof tool.execute !== 'function') {
    throw new ToolRegistrationError(`Tool "${name}" needs an execute function.`);
  }
  if (typeof options?.owner !== 'string' || !options.owner) {
    throw new ToolRegistrationError(`Tool "${name}" needs an owner.`);
  }
}

/** What the browser and agents see of a tool. */
function describeTool({ title, description, inputSchema, access, untrustedContent }: ToolDefinition<unknown>): string {
  return JSON.stringify([title, description, inputSchema, access, untrustedContent !== false]);
}

function cloneInput(input: unknown): unknown {
  try {
    const json = JSON.stringify(input);
    if (json !== undefined) {
      return JSON.parse(json);
    }
  } catch {
    // Reported below.
  }
  throw new ToolError('INVALID_INPUT', 'The input must be a JSON object.');
}

function toJsonValue(value: unknown): unknown {
  return value === undefined ? null : JSON.parse(JSON.stringify(value));
}

function describeInput(input: unknown): ConfirmationDetail[] {
  return Object.entries(input as Record<string, unknown>).map(([label, value]) => ({
    label,
    value: typeof value === 'string' ? value : JSON.stringify(value)
  }));
}

function cancelled(): ToolError {
  return new ToolError('CANCELLED', 'The call was cancelled. Nothing was changed.');
}

function throwIfAborted(signal: AbortSignal): void {
  if (signal.aborted) {
    throw cancelled();
  }
}

function createCorrelationId(): string {
  return Array.from(crypto.getRandomValues(new Uint8Array(6)), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/** Creates an isolated registry, for tests. Components should use `getToolRegistry`. */
export function createToolRegistry(): ToolRegistry {
  return new Registry();
}

const GLOBAL_KEY = Symbol.for('spfx-webmcp.registry.v1');

/** Returns the registry shared by every SPFx component on the page, creating it on first use. */
export function getToolRegistry(): ToolRegistry {
  const host = globalThis as unknown as Record<symbol, ToolRegistry | undefined>;
  const existing = host[GLOBAL_KEY];
  if (existing) {
    return existing;
  }
  const registry = createToolRegistry();
  Object.defineProperty(host, GLOBAL_KEY, { value: registry });
  return registry;
}
