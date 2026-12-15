import { ToolError } from 'spfx-webmcp';

/**
 * Checks the version (ETag) that an update is sent with. Without one, or with `*`, SharePoint would overwrite
 * whatever is there, including a change the user never saw.
 */
export function requireVersion(etag: unknown): string {
  if (typeof etag === 'string' && etag !== '' && etag !== '*') {
    return etag;
  }
  throw new ToolError(
    'CONFLICT',
    'SharePoint did not say which version this is, so changing it could overwrite someone else\'s work. Nothing was changed.'
  );
}
