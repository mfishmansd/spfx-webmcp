/** Set by a tenant administrator in the Tenant Wide Extensions list. All of them are optional. */
export interface WebMcpProperties {
  /** Names of the standard tools to offer. Without it, only the read tools are offered. */
  enabledTools?: string[];
  /** Ask the user before every write. Default `true`. */
  confirmWrites?: boolean;
  /** How long to wait for the user's answer. Default 120 seconds. */
  confirmationTimeoutSeconds?: number;
  /** Origin trial tokens that turn on WebMCP in Chrome or Edge for this SharePoint address. */
  originTrialTokens?: string[];
  /** Provide `document.modelContext` in browsers without it. Built-in agents do not see those tools. Default `false`. */
  usePolyfill?: boolean;
  /** Write full exceptions to the browser console. Default `false`. */
  debug?: boolean;
}

export interface Settings {
  /** `undefined` means every read tool. */
  readonly enabledTools: ReadonlySet<string> | undefined;
  readonly confirmWrites: boolean;
  readonly confirmationTimeoutMs: number;
  readonly originTrialTokens: readonly string[];
  readonly usePolyfill: boolean;
  readonly debug: boolean;
}

const DEFAULT_TIMEOUT_SECONDS = 120;

/**
 * Administrators type these as JSON, so the types cannot be trusted. Anything malformed falls back to the
 * safer choice: no tools for a bad allowlist, and confirmation unless it is exactly `false`.
 */
export function parseSettings(properties: WebMcpProperties | undefined): Settings {
  const { enabledTools, confirmWrites, confirmationTimeoutSeconds, originTrialTokens, usePolyfill, debug } =
    properties ?? {};
  const timeoutSeconds =
    typeof confirmationTimeoutSeconds === 'number' && confirmationTimeoutSeconds > 0
      ? Math.min(confirmationTimeoutSeconds, 600)
      : DEFAULT_TIMEOUT_SECONDS;

  return {
    enabledTools: enabledTools === undefined ? undefined : new Set(toStrings(enabledTools)),
    confirmWrites: confirmWrites !== false,
    confirmationTimeoutMs: timeoutSeconds * 1000,
    originTrialTokens: toStrings(originTrialTokens),
    usePolyfill: usePolyfill === true,
    debug: debug === true
  };
}

function toStrings(value: unknown): string[] {
  return Array.isArray(value) ? value.filter((entry): entry is string => typeof entry === 'string') : [];
}
