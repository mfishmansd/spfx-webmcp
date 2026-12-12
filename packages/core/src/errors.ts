import type { ToolErrorCode } from './types';

// Solutions bundle separate copies of this module, so `instanceof` cannot recognize errors across them.
const TOOL_ERROR_BRAND = Symbol.for('spfx-webmcp.toolError.v1');

const TOOL_ERROR_CODES: ReadonlySet<string> = new Set<ToolErrorCode>([
  'INVALID_INPUT',
  'TOOL_NOT_FOUND',
  'USER_DECLINED',
  'CONFIRMATION_TIMEOUT',
  'CONFIRMATION_UNAVAILABLE',
  'CANCELLED',
  'PERMISSION_DENIED',
  'NOT_FOUND',
  'CONFLICT',
  'THROTTLED',
  'INVALID_REQUEST',
  'INTERNAL_ERROR'
]);

/** An expected failure. Its message is sent to the agent, so keep it free of internal details. */
export class ToolError extends Error {
  public readonly code: ToolErrorCode;

  public constructor(code: ToolErrorCode, message: string) {
    super(message);
    this.name = 'ToolError';
    this.code = code;
    Object.defineProperty(this, TOOL_ERROR_BRAND, { value: true });
  }
}

export function isToolError(error: unknown): error is ToolError {
  return (
    typeof error === 'object' &&
    error !== null &&
    (error as Record<symbol, unknown>)[TOOL_ERROR_BRAND] === true &&
    TOOL_ERROR_CODES.has((error as ToolError).code)
  );
}

/** Thrown by `register` for programming mistakes. Never sent to agents. */
export class ToolRegistrationError extends Error {
  public constructor(message: string) {
    super(message);
    this.name = 'ToolRegistrationError';
  }
}

const SECRET_PATTERNS: readonly RegExp[] = [
  /\beyJ[\w-]+\.[\w-]+(?:\.[\w-]*)?/g, // JWT
  /\bBearer\s+[\w.~+/=-]+/gi,
  /\b0x[0-9A-F]{64,},[^"'<>\n]{10,40}/gi // SharePoint form digest
];

/** Last line of defense for messages that were built from a response or an exception. */
export function redactSecrets(text: string): string {
  return SECRET_PATTERNS.reduce((result, pattern) => result.replace(pattern, '[redacted]'), text);
}
