import type { BrowserStatus, ToolInputSchema } from './types';

/*
 * The only file that touches the browser's WebMCP API, which is a draft and still changes.
 * https://webmachinelearning.github.io/webmcp/
 */

type Execute = (input: unknown, options?: { signal?: AbortSignal }) => Promise<unknown>;

/** `window.toolManager`, the API in the specification since December 2026. */
interface ToolManager {
  registerTool(
    tool: {
      name: string;
      naturalLanguageProperties: {
        title?: string;
        description: string;
        inputSchema: object;
        outputSchema: object;
        annotations: {
          effectHint: 'none' | 'consequential';
          outputTrustHint: 'trusted' | 'untrusted';
          audienceHint: 'user';
        };
      };
      execute: Execute;
      signal: AbortSignal;
    },
    options: { signal: AbortSignal }
  ): Promise<void>;
}

/** `document.modelContext`, the API in Chrome 158 and Edge 159. */
interface ModelContext {
  registerTool(
    tool: {
      name: string;
      title?: string;
      description: string;
      inputSchema: object;
      execute: Execute;
      annotations: {
        readOnlyHint: boolean;
        consequentialHint: boolean;
        untrustedContentHint: boolean;
      };
    },
    options: { signal: AbortSignal }
  ): Promise<void>;
}

/** Every call resolves to a `ToolResult`. What `data` holds is up to the tool. */
const OUTPUT_SCHEMA = {
  type: 'object',
  properties: {
    ok: { type: 'boolean' },
    data: {},
    error: {
      type: 'object',
      properties: {
        code: { type: 'string' },
        message: { type: 'string' },
        correlationId: { type: 'string' }
      },
      required: ['code', 'message']
    }
  },
  required: ['ok']
};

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

function getToolManager(): ToolManager | undefined {
  if (typeof window === 'undefined') {
    return undefined;
  }
  const manager = (window as Window & { toolManager?: ToolManager }).toolManager;
  return typeof manager?.registerTool === 'function' ? manager : undefined;
}

function getModelContext(): ModelContext | undefined {
  if (typeof document === 'undefined') {
    return undefined;
  }
  const context = (document as Document & { modelContext?: ModelContext }).modelContext;
  return typeof context?.registerTool === 'function' ? context : undefined;
}

export function isWebMcpAvailable(): boolean {
  return getToolManager() !== undefined || getModelContext() !== undefined;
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

    if (!isWebMcpAvailable()) {
      this._onStatus(tool.name, 'unavailable');
      return;
    }

    const controller = new AbortController();
    this._controllers.set(tool.name, controller);
    this._onStatus(tool.name, 'pending');

    this._register(tool, controller.signal).then(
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
  private async _register(tool: BrowserTool, signal: AbortSignal): Promise<void> {
    const execute: Execute = (input, options) => this._invoke(tool.name, input, options?.signal);
    const title = tool.title ? { title: tool.title } : {};
    const manager = getToolManager();
    const context = getModelContext();

    if (manager) {
      try {
        await manager.registerTool(
          {
            name: tool.name,
            naturalLanguageProperties: {
              ...title,
              description: tool.description,
              inputSchema: tool.inputSchema,
              outputSchema: OUTPUT_SCHEMA,
              annotations: {
                effectHint: tool.readOnly ? 'none' : 'consequential',
                outputTrustHint: tool.untrustedContent ? 'untrusted' : 'trusted',
                audienceHint: 'user'
              }
            },
            execute,
            signal
          },
          // The specification moved `signal` into the tool on 2026-12-29. A browser built before that reads it here.
          { signal }
        );
        return;
      } catch (error) {
        // A browser part-way through the change may have `toolManager` in an earlier shape.
        if (!context || signal.aborted) {
          throw error;
        }
      }
    }

    await context!.registerTool(
      {
        name: tool.name,
        ...title,
        description: tool.description,
        inputSchema: tool.inputSchema,
        execute,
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
