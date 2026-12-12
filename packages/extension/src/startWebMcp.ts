import { isWebMcpAvailable, type ConfirmationProvider, type ToolRegistry } from 'spfx-webmcp';
import type { Settings } from './settings';
import type { AnyTool } from './tools';

export interface StartOptions {
  readonly registry: ToolRegistry;
  readonly owner: string;
  readonly settings: Settings;
  readonly tools: readonly AnyTool[];
  readonly loadPolyfill: () => Promise<void>;
  readonly warn: (message: string) => void;
}

const running = new WeakMap<ToolRegistry, () => void>();

/** Registers the enabled tools and returns a function that removes everything again. */
export function startWebMcp(options: StartOptions): () => void {
  const { registry, owner, settings, tools, loadPolyfill, warn } = options;

  // SharePoint can start a customizer again without disposing the previous one. Remove all of its tools, or
  // those the new settings no longer allow would stay available.
  running.get(registry)?.();

  registry.configure({
    confirmWrites: settings.confirmWrites,
    confirmationTimeoutMs: settings.confirmationTimeoutMs,
    debug: settings.debug
  });

  addOriginTrialTokens(settings.originTrialTokens);

  const cleanups = [registry.addConfirmationProvider(createLazyConfirmationProvider())];
  for (const tool of selectTools(tools, settings, warn)) {
    try {
      const handle = registry.register(tool, { owner });
      cleanups.push(() => handle.unregister());
    } catch (error) {
      warn((error as Error).message);
    }
  }

  if (settings.usePolyfill && !isWebMcpAvailable()) {
    // Not awaited, because it must not delay the page.
    loadPolyfill().then(
      () => registry.connectBrowser(),
      () => warn('The WebMCP polyfill could not be loaded.')
    );
  }

  const stop = (): void => cleanups.splice(0).forEach((cleanup) => cleanup());
  running.set(registry, stop);
  return stop;
}

/** Loads Fluent UI the first time somebody has to confirm, so it does not weigh down every page. */
function createLazyConfirmationProvider(): ConfirmationProvider {
  let provider: Promise<ConfirmationProvider> | undefined;
  const load = async (): Promise<ConfirmationProvider> => {
    const { createFluentConfirmationProvider } = await import(
      /* webpackChunkName: 'confirmation-dialog' */ 'spfx-webmcp/fluent'
    );
    return createFluentConfirmationProvider();
  };
  return {
    confirm: async (request) => {
      provider = provider ?? load();
      try {
        return (await provider).confirm(request);
      } catch (error) {
        // Try again next time, for example after a network failure.
        provider = undefined;
        throw error;
      }
    }
  };
}

function selectTools(tools: readonly AnyTool[], settings: Settings, warn: (message: string) => void): AnyTool[] {
  const { enabledTools } = settings;
  if (!enabledTools) {
    return tools.filter((tool) => tool.access === 'read');
  }
  const known = new Set(tools.map((tool) => tool.name));
  enabledTools.forEach((name) => {
    if (!known.has(name)) {
      warn(`enabledTools contains "${name}", which is not a standard tool.`);
    }
  });
  return tools.filter((tool) => enabledTools.has(tool.name));
}

function addOriginTrialTokens(tokens: readonly string[]): void {
  const existing = new Set(
    Array.from(document.head.querySelectorAll<HTMLMetaElement>('meta[http-equiv="origin-trial"]'), (meta) => meta.content)
  );
  tokens
    .filter((token) => !existing.has(token))
    .forEach((token) => {
      const meta = document.createElement('meta');
      meta.httpEquiv = 'origin-trial';
      meta.content = token;
      document.head.append(meta);
    });
}
