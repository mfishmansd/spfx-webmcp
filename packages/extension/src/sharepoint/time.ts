import type { SPFI } from '@pnp/sp';
import '@pnp/sp/batching';

export interface SiteTimes {
  /** The site's time zone, e.g. "(UTC-08:00) Pacific Time (US and Canada)". */
  readonly timeZone: string;
  /** The given times in the site's time zone, with its UTC offset. Empty where the input was not a time. */
  readonly times: string[];
}

/** How SharePoint REST writes a time: always in UTC, sometimes with fractions of a second. */
const UTC_TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/;

/**
 * Lists and search write the same UTC time differently, e.g. 2026-12-10T17:00:00Z and 2026-12-10T17:00:00.0000000Z.
 * Some properties, such as a site's Created, leave out the Z. They are UTC too, but JavaScript would read them as
 * the browser's local time.
 */
export function toIsoDate(value: string | undefined): string {
  const utc = value && /T\d{2}:\d{2}(:\d{2}(\.\d+)?)?$/.test(value) ? `${value}Z` : value;
  const time = utc ? Date.parse(utc) : NaN;
  return isNaN(time) ? '' : new Date(time).toISOString().replace(/\.000Z$/, 'Z');
}

/**
 * Converts UTC times to the site's regional time zone. SharePoint does the conversion, so daylight saving follows
 * the site's settings rather than the browser's. Every conversion goes in one batched request.
 */
export async function toSiteTimes(sp: SPFI, utcTimes: readonly (string | undefined)[]): Promise<SiteTimes> {
  const normalized = utcTimes.map(toIsoDate);
  const unique = [...new Set(normalized.filter(Boolean))];
  const [batched, execute] = sp.batched();
  const timeZone = batched.web.regionalSettings.timeZone;
  const info = timeZone.select('Description')<{ Description: string }>();
  const locals = unique.map((utc) => timeZone.utcToLocalTime(utc));
  await execute();

  const [{ Description }, ...converted] = await Promise.all([info, ...locals]);
  const byUtc = new Map(unique.map((utc, index) => [utc, withOffset(utc, String(converted[index]))]));
  return { timeZone: Description, times: normalized.map((utc) => byUtc.get(utc) ?? '') };
}

/**
 * Converts every UTC time found in the values, such as the date columns of list items, and returns copies.
 * Returns the values unchanged, without a request, when there are none.
 */
export async function localizeTimes<T>(
  sp: SPFI,
  values: readonly T[]
): Promise<{ readonly values: T[]; readonly timeZone?: string }> {
  const found: string[] = [];
  const visit = (value: unknown, replace?: (value: unknown) => unknown): unknown => {
    if (typeof value === 'string') {
      if (!UTC_TIME.test(value)) {
        return value;
      }
      if (replace) {
        return replace(value);
      }
      found.push(value);
      return value;
    }
    if (Array.isArray(value)) {
      return value.map((entry) => visit(entry, replace));
    }
    if (value && typeof value === 'object') {
      return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, visit(entry, replace)]));
    }
    return value;
  };

  values.forEach((value) => visit(value));
  if (found.length === 0) {
    return { values: [...values] };
  }
  const { timeZone, times } = await toSiteTimes(sp, found);
  const byUtc = new Map(found.map((utc, index) => [utc, times[index]]));
  return { values: values.map((value) => visit(value, (utc) => byUtc.get(utc as string) ?? utc) as T), timeZone };
}

/** SharePoint returns local time without an offset. Adds it, e.g. 2026-12-10T09:00:00 becomes …T09:00:00-08:00. */
function withOffset(utc: string, local: string): string {
  const wallClock = local.replace(/(\.\d+)?(Z|[+-]\d{2}:\d{2})?$/, '').slice(0, 19);
  const minutes = Math.round((Date.parse(`${wallClock}Z`) - Date.parse(utc)) / 60000);
  const sign = minutes < 0 ? '-' : '+';
  const pad = (value: number): string => String(value).padStart(2, '0');
  return `${wallClock}${sign}${pad(Math.floor(Math.abs(minutes) / 60))}:${pad(Math.abs(minutes) % 60)}`;
}
