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
  /** How many batched requests were sent. */
  public batches: number = 0;
  private readonly _routes: Route[] = [];
  private _timeZone: { description: string; offsetMinutes: number } = {
    description: '(UTC) Coordinated Universal Time',
    offsetMinutes: 0
  };

  public constructor() {
    global.fetch = jest.fn(async (input: unknown, init?: RequestInit) => {
      const absolute = decodeURIComponent(String(input));
      const method = init?.method ?? 'GET';
      const url = absolute.replace(`${WEB_URL}/_api/`, '');
      if (url === '$batch') {
        return this._batch(String(init?.body));
      }
      this.requests.push({
        method,
        url,
        body: init?.body ? JSON.parse(init.body as string) : undefined,
        ifMatch: new Headers(init?.headers).get('IF-Match') ?? undefined
      });

      const route = this._route(method, url);
      return new Response(JSON.stringify(route.body), {
        status: route.status,
        headers: { 'Content-Type': 'application/json' }
      });
    }) as typeof fetch;
  }

  /** The site's regional time zone. Without this, it is UTC. */
  public timeZone(description: string, offsetMinutes: number): this {
    this._timeZone = { description, offsetMinutes };
    return this;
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
      'odata.etag': '"3"',
      Id: 7
    }).on('GET', /getList\('\/sites\/hr\/SitePages'\)\/items\(7\)\/FieldValuesAsText/i, values);
  }

  public sent(method: string): SentRequest[] {
    return this.requests.filter((request) => request.method === method);
  }
  private _route(method: string, url: string): { readonly body: unknown; readonly status: number } {
    const zone = this._timeZoneAnswer(method, url);
    if (zone) {
      return { body: zone, status: 200 };
    }
    const route = this._routes.find(
      (entry) =>
        entry.method === method && (typeof entry.url === 'string' ? url.startsWith(entry.url) : entry.url.test(url))
    );
    if (!route) {
      throw new Error(`Unexpected request: ${method} ${url}`);
    }
    return route;
  }

  /** Answers time zone requests as SharePoint does, so that tests need no routes for them. */
  private _timeZoneAnswer(method: string, url: string): object | undefined {
    if (method === 'GET' && /^web\/regionalsettings\/timezone\?/i.test(url)) {
      return { Description: this._timeZone.description };
    }
    const utc = /^web\/regionalsettings\/timezone\/utctolocaltime\('([^']+)'\)$/i.exec(url)?.[1];
    if (method === 'POST' && utc) {
      const local = new Date(Date.parse(utc) + this._timeZone.offsetMinutes * 60000).toISOString().slice(0, 19);
      return { value: local };
    }
    return undefined;
  }

  /** Answers a PnPjs batch: each request in it goes through the same routes. */
  private _batch(body: string): Response {
    this.batches++;
    const parts = [...body.matchAll(/^(GET|POST|PATCH|MERGE|DELETE) (\S+) HTTP\/1\.1$/gm)].map(([, method, url]) => {
      const route = this._route(method, decodeURIComponent(url).replace(`${WEB_URL}/_api/`, ''));
      return [
        '--batchresponse_1',
        'Content-Type: application/http',
        'Content-Transfer-Encoding: binary',
        '',
        `HTTP/1.1 ${route.status} Status`,
        'Content-Type: application/json',
        '',
        JSON.stringify(route.body)
      ].join('\n');
    });
    return new Response(`${parts.join('\n')}\n--batchresponse_1--\n`, {
      status: 200,
      headers: { 'Content-Type': 'multipart/mixed; boundary=batchresponse_1' }
    });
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
