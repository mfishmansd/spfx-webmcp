import type { Column, DataProvider, Row, Rows, Source } from './data';

export const SAMPLE_SOURCE: Source = { id: 'sample', title: 'Sample: coffee shop sales' };

const COLUMNS: readonly Column[] = [
  { name: 'Date', title: 'Date', type: 'date' },
  { name: 'Shop', title: 'Shop', type: 'text' },
  { name: 'Product', title: 'Product', type: 'text' },
  { name: 'Revenue', title: 'Revenue', type: 'number' },
  { name: 'Orders', title: 'Orders', type: 'number' },
  { name: 'Event', title: 'Event', type: 'text' }
];

const SHOPS: Readonly<Record<string, number>> = { Harbor: 1.2, Station: 1.45, 'Old Town': 0.9, Campus: 1 };
const PRODUCTS: Readonly<Record<string, { readonly share: number; readonly price: number }>> = {
  Coffee: { share: 5200, price: 4 },
  Pastries: { share: 2600, price: 3.5 },
  Sandwiches: { share: 2100, price: 8 },
  Tea: { share: 1100, price: 3 }
};
const MONTHS = 12;

/** Things that happened, so that there is something to find out when a month looks odd. */
const EVENTS: readonly { readonly monthsAgo: number; readonly shop: string; readonly event: string; readonly factor: number }[] = [
  { monthsAgo: 5, shop: 'Station', event: 'Closed two weeks for repairs', factor: 0.4 },
  { monthsAgo: 4, shop: 'Station', event: 'Reopening offer', factor: 1.1 },
  { monthsAgo: 2, shop: 'Harbor', event: 'Food festival next door', factor: 1.7 }
];

/** Made-up sales for the last twelve full months. The same every time, apart from the dates. */
export function createSampleRows(now: Date): Row[] {
  const rows: Row[] = [];
  for (let monthsAgo = MONTHS; monthsAgo >= 1; monthsAgo--) {
    const date = new Date(now.getFullYear(), now.getMonth() - monthsAgo, 15).toISOString();
    Object.entries(SHOPS).forEach(([shop, size], shopIndex) => {
      const event = EVENTS.find((candidate) => candidate.monthsAgo === monthsAgo && candidate.shop === shop);
      Object.entries(PRODUCTS).forEach(([product, { share, price }], productIndex) => {
        const growth = 1 + (MONTHS - monthsAgo) * 0.01;
        const variation = 1 + 0.06 * Math.sin(monthsAgo * 1.7 + shopIndex * 2.1 + productIndex);
        const revenue = Math.round(share * size * growth * variation * (event?.factor ?? 1));
        rows.push({
          Date: date,
          Shop: shop,
          Product: product,
          Revenue: revenue,
          Orders: Math.round(revenue / price),
          Event: event?.event
        });
      });
    });
  }
  return rows;
}

/** Puts the sample in front of the sources of another provider. */
export class SampleDataProvider implements DataProvider {
  public constructor(private readonly _other: DataProvider) {}

  public async getSources(): Promise<readonly Source[]> {
    return [SAMPLE_SOURCE, ...(await this._other.getSources())];
  }

  public async getColumns(sourceId: string): Promise<readonly Column[]> {
    return sourceId === SAMPLE_SOURCE.id ? COLUMNS : this._other.getColumns(sourceId);
  }

  public async getRows(sourceId: string, columns: readonly Column[]): Promise<Rows> {
    return sourceId === SAMPLE_SOURCE.id
      ? { rows: createSampleRows(new Date()), isComplete: true }
      : this._other.getRows(sourceId, columns);
  }
}
