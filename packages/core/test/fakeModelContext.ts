interface RegisteredTool {
  name: string;
  annotations: Record<string, boolean>;
  execute(input: unknown, options?: { signal?: AbortSignal }): Promise<unknown>;
}

/** Mirrors the behavior observed in Chrome 158 and Edge 159 (see docs/research.md). */
export class FakeModelContext {
  public readonly tools = new Map<string, RegisteredTool>();

  public async registerTool(tool: RegisteredTool, options: { signal: AbortSignal }): Promise<void> {
    if (this.tools.has(tool.name)) {
      throw new DOMException('Duplicate tool name', 'InvalidStateError');
    }
    this.tools.set(tool.name, tool);
    options.signal.addEventListener('abort', () => this.tools.delete(tool.name));
  }

  public install(): this {
    Object.defineProperty(document, 'modelContext', { value: this, configurable: true });
    return this;
  }

  public static uninstall(): void {
    delete (document as unknown as Record<string, unknown>).modelContext;
  }
}

interface ManagedTool {
  name: string;
  naturalLanguageProperties: {
    description: string;
    inputSchema: object;
    outputSchema: object;
    annotations: Record<string, string>;
  };
  execute(input: unknown, options?: { signal?: AbortSignal }): Promise<unknown>;
  readonly signal: AbortSignal;
}

/** Follows the specification of 2026-12-29, which takes `signal` in the tool. No browser we could test had it. */
export class FakeToolManager {
  public readonly tools = new Map<string, ManagedTool>();

  public async registerTool(tool: ManagedTool): Promise<void> {
    if (this.tools.has(tool.name)) {
      throw new DOMException('Duplicate tool name', 'InvalidStateError');
    }
    if (typeof tool.naturalLanguageProperties.outputSchema !== 'object') {
      throw new TypeError('outputSchema is required');
    }
    this.tools.set(tool.name, tool);
    tool.signal.addEventListener('abort', () => this.tools.delete(tool.name));
  }

  public install(): this {
    Object.defineProperty(window, 'toolManager', { value: this, configurable: true });
    return this;
  }

  public static uninstall(): void {
    delete (window as unknown as Record<string, unknown>).toolManager;
  }
}

export const flush = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));
