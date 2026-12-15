import type { SharePointContext } from '../src/sharepoint/client';

export const WEB_URL = 'https://contoso.sharepoint.com/sites/hr';
export const PAGE_PATH = '/sites/hr/SitePages/Welcome.aspx';

export const context = {
  pageContext: {
    web: { absoluteUrl: WEB_URL, serverRelativeUrl: '/sites/hr', title: 'HR' },
    legacyPageContext: { formDigestValue: `0xABC,${new Date().toUTCString()}`, formDigestTimeoutSeconds: 1800 }
  }
} as unknown as SharePointContext;

interface Route {
  readonly method: string;
  readonly url: string | RegExp;
  readonly body: unknown;
  readonly status: number;
}

export interface SentRequest {
  readonly method: string;
  /** Decoded, and relative to the web's `_api`. */
  readonly url: string;
  readonly body: unknown;
  readonly ifMatch: string | undefined;
}

/** Answers the REST calls PnPjs makes, so the tests cover the real requests. */
export class FakeSharePoint {
  public readonly requests: SentRequest[] = [];
  private readonly _routes: Route[] = [];

  public constructor() {
    global.fetch = jest.fn(async (input: unknown, init?: RequestInit) => {
      const absolute = decodeURIComponent(String(input));
      const method = init?.method ?? 'GET';
      const url = absolute.replace(`${WEB_URL}/_api/`, '');
      this.requests.push({
        method,
        url,
        body: init?.body ? JSON.parse(init.body as string) : undefined,
        ifMatch: new Headers(init?.headers).get('IF-Match') ?? undefined
      });

      const route = this._routes.find(
        (entry) =>
          entry.method === method && (typeof entry.url === 'string' ? url.startsWith(entry.url) : entry.url.test(url))
      );
      if (!route) {
        throw new Error(`Unexpected request: ${method} ${url}`);
      }
      return new Response(JSON.stringify(route.body), {
        status: route.status,
        headers: { 'Content-Type': 'application/json' }
      });
    }) as typeof fetch;
  }

  public on(method: string, url: string | RegExp, body: unknown, status: number = 200): this {
    this._routes.push({ method, url, body, status });
    return this;
  }

  /** Like `on`, but takes priority over every route added before it. */
  public override(method: string, url: string | RegExp, body: unknown, status: number = 200): this {
    this._routes.unshift({ method, url, body, status });
    return this;
  }

  /** The current page's list item, with optional column values. */
  public withPage(values: Record<string, string> = {}): this {
    return this.on('GET', /getFileByServerRelativePath\(.*\)\/ListItemAllFields/i, {
      Id: 7
    }).on('GET', /getList\('\/sites\/hr\/SitePages'\)\/items\(7\)\/FieldValuesAsText/i, values);
  }

  public sent(method: string): SentRequest[] {
    return this.requests.filter((request) => request.method === method);
  }
}

export const field = (InternalName: string, TypeAsString: string, extra: object = {}): object => ({
  InternalName,
  EntityPropertyName: InternalName,
  Title: InternalName,
  TypeAsString,
  Required: false,
  ...extra
});
