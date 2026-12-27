/** A JSON Schema object. Tool inputs are always objects, so the root must be `type: "object"`. */
export interface ToolInputSchema {
  type: 'object';
  properties?: Record<string, unknown>;
  required?: readonly string[];
  additionalProperties?: boolean | Record<string, unknown>;
  [keyword: string]: unknown;
}

/** `read` tools never change state. `write` tools do, and need the user's confirmation by default. */
export type ToolAccess = 'read' | 'write';

export interface ToolExecutionContext {
  /** Aborted when the agent cancels the call. Pass it on to long-running requests. */
  readonly signal: AbortSignal;
}

export interface ConfirmationDetail {
  readonly label: string;
  readonly value: string;
}

/** What a write tool is about to do, resolved before the user is asked. */
export interface PreparedCall<TInput> {
  /** Passed to `execute` instead of the agent's input. Resolve defaults such as "the current page" here. */
  readonly input: TInput;
  /** One sentence describing the change. */
  readonly summary: string;
  readonly details?: readonly ConfirmationDetail[];
}

export interface ToolDefinition<TInput = Record<string, unknown>> {
  /** Namespaced name such as `contacts.team.list`: letters, digits, `_`, `-` and at least one `.`. */
  readonly name: string;
  readonly title?: string;
  readonly description: string;
  readonly inputSchema: ToolInputSchema;
  readonly access: ToolAccess;
  /** Set to `false` only if the result can never contain user-generated content. Defaults to `true`. */
  readonly untrustedContent?: boolean;
  /** Must not change state: it runs before the user has agreed to anything. */
  prepare?(input: TInput, context: ToolExecutionContext): PreparedCall<TInput> | Promise<PreparedCall<TInput>>;
  /** Return JSON-serializable data. Throw `ToolError` to tell the agent what went wrong. */
  execute(input: TInput, context: ToolExecutionContext): unknown;
}

export type ToolErrorCode =
  | 'INVALID_INPUT'
  | 'TOOL_NOT_FOUND'
  | 'USER_DECLINED'
  | 'CONFIRMATION_TIMEOUT'
  | 'CONFIRMATION_UNAVAILABLE'
  | 'CANCELLED'
  | 'PERMISSION_DENIED'
  | 'NOT_FOUND'
  | 'CONFLICT'
  | 'THROTTLED'
  | 'INVALID_REQUEST'
  | 'INTERNAL_ERROR';

export interface ToolFailure {
  readonly ok: false;
  readonly error: {
    readonly code: ToolErrorCode;
    readonly message: string;
    /** Matches the id written to the browser console for unexpected failures. */
    readonly correlationId?: string;
  };
}

export interface ToolSuccess {
  readonly ok: true;
  readonly data: unknown;
}

/** Every call resolves to this shape. Calls never reject. */
export type ToolResult = ToolSuccess | ToolFailure;

export interface RegisterOptions {
  /** Stable id of the contributing component, normally its SPFx manifest id. */
  readonly owner: string;
  /**
   * What to do when this owner already registered the name. `stack` (default) keeps the earlier one and
   * restores it when this one is removed, which suits several instances of one web part. `replace` drops it.
   */
  readonly onExisting?: 'stack' | 'replace';
}

export interface ToolHandle {
  readonly name: string;
  /** Safe to call more than once. */
  unregister(): void;
  /**
   * Makes this registration the active one, when several instances of a component registered the same name.
   * Call it when the user turns to this instance, or let `activateOnInteraction` do it. Missing when an older
   * copy of the library created the page's registry.
   */
  activate?(): void;
}

/** Whether the browser's own WebMCP implementation has the tool. */
export type BrowserStatus = 'unavailable' | 'pending' | 'registered' | 'failed';

export interface ToolInfo {
  readonly name: string;
  readonly title?: string;
  readonly description: string;
  readonly inputSchema: ToolInputSchema;
  readonly access: ToolAccess;
  readonly owner: string;
  readonly browserStatus: BrowserStatus;
}

export interface ConfirmationRequest {
  readonly toolName: string;
  readonly toolTitle: string;
  readonly summary: string;
  readonly details: readonly ConfirmationDetail[];
  /** Aborted when the call is cancelled or times out. Close the prompt when it fires. */
  readonly signal: AbortSignal;
}

export interface ConfirmationProvider {
  /** Resolve `true` only when the user explicitly agreed. */
  confirm(request: ConfirmationRequest): Promise<boolean>;
}

export interface RegistryConfiguration {
  /** Ask the user before running write tools. Defaults to `true`. */
  readonly confirmWrites: boolean;
  /** How long to wait for an answer, in milliseconds. Defaults to 120000. */
  readonly confirmationTimeoutMs: number;
  /** Write full exceptions to the console. They can contain sensitive data. Defaults to `false`. */
  readonly debug: boolean;
}

/**
 * The page-wide registry. Solutions bundle their own copy of this library, possibly at different versions,
 * and all of them share one instance, so within a contract version this interface may only gain optional members.
 */
export interface ToolRegistry {
  readonly contractVersion: 1;
  /** Throws `ToolRegistrationError` if the definition is invalid or another owner has the name. */
  register<TInput>(tool: ToolDefinition<TInput>, options: RegisterOptions): ToolHandle;
  list(): ToolInfo[];
  execute(name: string, input?: unknown, options?: { signal?: AbortSignal }): Promise<ToolResult>;
  /** Notifies on any change to the tools or their browser status. Returns an unsubscribe function. */
  subscribe(listener: () => void): () => void;
  configure(configuration: Partial<RegistryConfiguration>): void;
  /** The most recently added provider is used. Returns a function that removes it. */
  addConfirmationProvider(provider: ConfirmationProvider): () => void;
  /** Re-check for the browser's WebMCP API, for example after loading a polyfill. Returns whether it exists. */
  connectBrowser(): boolean;
}
