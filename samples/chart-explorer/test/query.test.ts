import type { Column, Row } from '../src/webparts/chartExplorer/data';
import { resolveQuery, runQuery, type ChartQuery, type Point } from '../src/webparts/chartExplorer/query';
import { createSampleRows } from '../src/webparts/chartExplorer/sampleData';
import { formatTicks, getTicks } from '../src/webparts/chartExplorer/scale';

const columns: Column[] = [
  { name: 'Team', title: 'Team name', type: 'text' },
  { name: 'Cost', title: 'Cost', type: 'number' },
  { name: 'Due', title: 'Due', type: 'date' }
];
const rows: Row[] = [
  { Team: 'Red', Cost: 10, Due: new Date(2026, 0, 31).toISOString() },
  { Team: 'Red', Cost: 30, Due: new Date(2026, 2, 1).toISOString() },
  { Team: 'Blue', Cost: 5, Due: new Date(2026, 2, 31).toISOString() },
  { Team: 'Green', Cost: undefined, Due: undefined },
  { Team: undefined, Cost: 1, Due: undefined }
];
const run = (query: ChartQuery): Point[] => runQuery(rows, resolveQuery(columns, query));
const values = (query: ChartQuery): [string, number][] => run(query).map(({ key, value }) => [key, value]);

describe('runQuery', () => {
  it('counts, adds up and averages, largest first', () => {
    expect(values({ measure: 'count', groupBy: 'team NAME' })).toEqual([['Red', 2], ['(blank)', 1], ['Blue', 1], ['Green', 1]]);
    expect(values({ measure: 'sum', valueColumn: 'Cost', groupBy: 'Team' })).toEqual([['Red', 40], ['Blue', 5], ['(blank)', 1], ['Green', 0]]);
    // Green has no costs, so it has no average.
    expect(values({ measure: 'average', valueColumn: 'Cost', groupBy: 'Team' })).toEqual([['Red', 20], ['Blue', 5], ['(blank)', 1]]);
  });

  it('includes months without rows', () => {
    expect(values({ measure: 'count', groupBy: 'Due' })).toEqual([['2026-01', 1], ['2026-02', 0], ['2026-03', 2]]);
    expect(values({ measure: 'count', groupBy: 'Due', interval: 'quarter' })).toEqual([['2026-Q1', 3]]);
  });

  it('combines the smallest groups and averages their rows, not their averages', () => {
    const points = run({ measure: 'average', valueColumn: 'Cost', groupBy: 'Team', limit: 2 });
    expect(points.map(({ label }) => label)).toEqual(['Red', 'Blue', 'Other (1)']);
    const all = runQuery(
      [{ Team: 'A', Cost: 9 }, { Team: 'B', Cost: 8 }, { Team: 'C', Cost: 6 }, { Team: 'C', Cost: 6 }, { Team: 'D', Cost: 0 }],
      resolveQuery(columns, { measure: 'average', valueColumn: 'Cost', groupBy: 'Team', limit: 2 })
    );
    expect(all[2]).toMatchObject({ label: 'Other (2)', value: 4, rows: 3 });
  });

  it('filters text, numbers, dates and blanks', () => {
    const count = (column: string, operator: 'equals' | 'notEquals' | 'contains' | 'atLeast' | 'atMost', value: string | number): number =>
      run({ measure: 'count', groupBy: 'Team', filters: [{ column, operator, value }] }).reduce((sum, point) => sum + point.value, 0);
    expect(count('Team', 'equals', 'red')).toBe(2);
    expect(count('Team', 'contains', 'e')).toBe(4);
    expect(count('Team', 'equals', '(blank)')).toBe(1);
    expect(count('Cost', 'atLeast', '10')).toBe(2);
    expect(count('Due', 'equals', '2026-03')).toBe(2);
    expect(count('Due', 'atMost', '2026-03')).toBe(3);
    expect(count('Due', 'atMost', '2026-03-01')).toBe(2);
  });

  it.each<[ChartQuery, RegExp]>([
    [{ measure: 'count', groupBy: 'Nope' }, /no column "Nope".*Team name/],
    [{ measure: 'sum', groupBy: 'Team' }, /valueColumn/],
    [{ measure: 'sum', valueColumn: 'Team', groupBy: 'Team' }, /not a number/],
    [{ measure: 'count', groupBy: 'Team', interval: 'month' }, /not a date/],
    [{ measure: 'count', groupBy: 'Team', filters: [{ column: 'Due', operator: 'equals', value: 'March' }] }, /like 2026/],
    [{ measure: 'count', groupBy: 'Team', filters: [{ column: 'Cost', operator: 'equals', value: 'lots' }] }, /number/]
  ])('explains what is wrong with %j', (query, message) => {
    expect(() => run(query)).toThrow(message);
  });

  it('refuses too many periods', () => {
    expect(() => run({ measure: 'count', groupBy: 'Due', interval: 'day' })).not.toThrow();
    const long = [...rows, { Due: new Date(2020, 0, 1).toISOString() }];
    expect(() => runQuery(long, resolveQuery(columns, { measure: 'count', groupBy: 'Due', interval: 'day' }))).toThrow(/longer interval/);
  });
});

describe('sample data', () => {
  it('has twelve full months and a dip that the Event column explains', () => {
    const sample = createSampleRows(new Date(2026, 11, 31));
    const sampleColumns: Column[] = [
      { name: 'Date', title: 'Date', type: 'date' },
      { name: 'Revenue', title: 'Revenue', type: 'number' }
    ];
    const months = runQuery(sample, resolveQuery(sampleColumns, { measure: 'sum', valueColumn: 'Revenue', groupBy: 'Date' }));
    expect(months).toHaveLength(12);
    expect([months[0].key, months[11].key]).toEqual(['2025-12', '2026-11']);
    const lowest = months.reduce((low, point) => (point.value < low.value ? point : low));
    expect(lowest.key).toBe('2026-07');
    expect(sample.find(({ Event }) => Event === 'Closed two weeks for repairs')?.Shop).toBe('Station');
  });
});

describe('axis', () => {
  it('uses round numbers that include zero', () => {
    expect(getTicks([3, 97])).toEqual([0, 50, 100]);
    expect(getTicks([-4, 12])).toEqual([-5, 0, 5, 10, 15]);
    expect(getTicks([0.1, 0.3])).toEqual([0, 0.1, 0.2, 0.3]);
    expect(getTicks([0])).toEqual([0, 1]);
    expect(formatTicks([0, 5000, 10000])).toEqual(['0', '5K', '10K']);
    expect(formatTicks([0, 5000])).toEqual(['0', '5,000']);
  });
});
