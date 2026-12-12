import type { BrowserStatus, ToolInputSchema } from './types';

/*
 * The only file that touches the browser's WebMCP API, which is a draft and still changes.
 * https://webmachinelearning.github.io/webmcp/
 */

interface ModelContextTool {
  name: string;
  title?: string;
  description: string;
  inputSchema: object;
  execute(input: unknown, options?: { signal?: AbortSignal }): Promise<unknown>;
  annotations: {
    readOnlyHint: boolean;
    consequentialHint: boolean;
    untrustedContentHint: boolean;
  };
}

interface ModelContext {
  registerTool(tool: ModelContextTool, options: { signal: AbortSignal }): Promise<void>;
}

export interface BrowserTool {
  readonly name: string;
  readonly title?: string;
  readonly description: string;
  readonly inputSchema: ToolInputSchema;
  readonly readOnly: boolean;
  readonly untrustedContent: boolean;
}

type Invoke = (name: string, input: unknown, signal: AbortSignal | undefined) => Promise<unknown>;
type StatusListener = (name: string, status: BrowserStatus) => void;

function getModelContext(): ModelContext | undefined {
  if (typeof document === 'undefined') {
    return undefined;
  }
  const context = (document as Document & { modelContext?: ModelContext }).modelContext;
  return typeof context?.registerTool === 'function' ? context : undefined;
}

export function isWebMcpAvailable(): boolean {
  return getModelContext() !== undefined;
}

/** Keeps the browser's tool list in step with the registry. */
export class BrowserMirror {
  private readonly _controllers = new Map<string, AbortController>();

  public constructor(
    private readonly _invoke: Invoke,
    private readonly _onStatus: StatusListener
  ) {}

  public add(tool: BrowserTool): void {
    this.remove(tool.name);

    const context = getModelContext();
    if (!context) {
      this._onStatus(tool.name, 'unavailable');
      return;
    }

    const controller = new AbortController();
    this._controllers.set(tool.name, controller);
    this._onStatus(tool.name, 'pending');

    this._register(context, tool, controller.signal).then(
      () => this._settle(tool.name, controller, 'registered'),
      () => this._settle(tool.name, controller, 'failed')
    );
  }

  public remove(name: string): void {
    const controller = this._controllers.get(name);
    this._controllers.delete(name);
    controller?.abort();
  }

  // Async so that a synchronous throw from an older implementation becomes a rejection.
  private async _register(context: ModelContext, tool: BrowserTool, signal: AbortSignal): Promise<void> {
    await context.registerTool(
      {
        name: tool.name,
        ...(tool.title ? { title: tool.title } : {}),
        description: tool.description,
        inputSchema: tool.inputSchema,
        execute: (input, options) => this._invoke(tool.name, input, options?.signal),
        annotations: {
          readOnlyHint: tool.readOnly,
          consequentialHint: !tool.readOnly,
          untrustedContentHint: tool.untrustedContent
        }
      },
      { signal }
    );
  }

  private _settle(name: string, controller: AbortController, status: BrowserStatus): void {
    // Ignore the outcome if the tool was removed or re-registered in the meantime.
    if (this._controllers.get(name) === controller) {
      this._onStatus(name, status);
    }
  }
}
