import { isToolError, ToolError, type ToolErrorCode } from 'spfx-webmcp';

const STATUS_ERRORS: Readonly<Record<number, readonly [ToolErrorCode, string]>> = {
  400: ['INVALID_REQUEST', 'SharePoint rejected the request. Check the query, filter and column names.'],
  401: ['PERMISSION_DENIED', 'The current user is not signed in or does not have access.'],
  403: ['PERMISSION_DENIED', 'The current user does not have permission to do this.'],
  404: ['NOT_FOUND', 'SharePoint could not find the requested item, or the current user cannot see it.'],
  409: ['CONFLICT', 'The item changed or already exists. Read it again before retrying.'],
  412: ['CONFLICT', 'The item changed. Read it again before retrying.'],
  423: ['CONFLICT', 'The item is checked out or locked by someone else.'],
  429: ['THROTTLED', 'SharePoint is limiting requests. Wait before trying again.'],
  503: ['THROTTLED', 'SharePoint is busy. Wait before trying again.']
};

/**
 * Turns a failed SharePoint request into a message that is safe to send to an agent. PnPjs puts the whole
 * response body in its error message, so that text is never passed on.
 */
export function toToolError(error: unknown): unknown {
  if (isToolError(error)) {
    return error;
  }
  const mapped = STATUS_ERRORS[(error as { status?: number } | undefined)?.status ?? 0];
  return mapped ? new ToolError(...mapped) : error;
}

export function isNotFound(error: unknown): boolean {
  return (error as { status?: number } | undefined)?.status === 404;
}
