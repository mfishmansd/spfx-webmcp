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

export const flush = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));
