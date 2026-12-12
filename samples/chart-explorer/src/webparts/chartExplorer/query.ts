import { ToolError } from 'spfx-webmcp';
import type { Column, Row } from './data';

export const MEASURES = ['count', 'sum', 'average'] as const;
export const INTERVALS = ['day', 'month', 'quarter', 'year'] as const;
export const OPERATORS = ['equals', 'notEquals', 'contains', 'atLeast', 'atMost'] as const;

export type Measure = (typeof MEASURES)[number];
export type Interval = (typeof INTERVALS)[number];
export type Operator = (typeof OPERATORS)[number];

export interface Filter {
  readonly column: string;
  readonly operator: Operator;
  readonly value: string | number;
}

/** Columns are given by internal name or title. */
export interface ChartQuery {
  readonly measure: Measure;
  /** Needed for `sum` and `average`. */
  readonly valueColumn?: string;
  readonly groupBy: string;
  /** For date columns. Defaults to `month`. */
  readonly interval?: Interval;
  readonly filters?: readonly Filter[];
  /** For other columns: how many groups to show before the rest becomes "Other". */
  readonly limit?: number;
}

/** A query whose columns have been checked. */
export interface ResolvedQuery {
  readonly measure: Measure;
  readonly valueColumn?: Column;
  readonly groupBy: Column;
  readonly interval?: Interval;
  readonly filters: readonly { readonly column: Column; readonly operator: Operator; readonly value: string | number }[];
  readonly limit: number;
}

export interface Point {
  /** Stable id, such as "2026-03" or "Harbor". */
  readonly key: string;
  readonly label: string;
  readonly value: number;
  /** How many rows are behind the value. */
  readonly rows: number;
}

const DEFAULT_LIMIT = 12;
const MAX_PERIODS = 62;
const OTHER_KEY = 'other-groups';
const BLANK = '(blank)';
const DATE_VALUE = /^\d{4}(-\d{2}(-\d{2})?)?$/;

const pad = (value: number): string => String(value).padStart(2, '0');

/** Local date, because SharePoint stores the local midnight of date columns in UTC. */
const toLocalDate = (value: string): string => {
  const date = new Date(value);
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
};

function findColumn(columns: readonly Column[], nameOrTitle: string): Column {
  const wanted = nameOrTitle.trim().toLowerCase();
  const column =
    columns.find(({ name }) => name.toLowerCase() === wanted) ?? columns.find(({ title }) => title.toLowerCase() === wanted);
  if (!column) {
    throw new ToolError(
      'INVALID_INPUT',
      `There is no column "${nameOrTitle}". Columns: ${columns.map(({ title }) => title).join(', ')}.`
    );
  }
  return column;
}

export function resolveQuery(columns: readonly Column[], query: ChartQuery): ResolvedQuery {
  const groupBy = findColumn(columns, query.groupBy);
  if (query.interval && groupBy.type !== 'date') {
    throw new ToolError('INVALID_INPUT', `interval only applies to dates, and "${groupBy.title}" is not a date.`);
  }

  let valueColumn: Column | undefined;
  if (query.measure !== 'count') {
    if (!query.valueColumn) {
      throw new ToolError('INVALID_INPUT', `Provide valueColumn for "${query.measure}".`);
    }
    valueColumn = findColumn(columns, query.valueColumn);
    if (valueColumn.type !== 'number') {
      throw new ToolError('INVALID_INPUT', `"${valueColumn.title}" is not a number column.`);
    }
  }

  const filters = (query.filters ?? []).map(({ column: name, operator, value }) => {
    const column = findColumn(columns, name);
    if (column.type === 'number' && (operator === 'contains' || String(value).trim() === '' || Number.isNaN(Number(value)))) {
      throw new ToolError('INVALID_INPUT', `"${column.title}" is a number. Compare it with a number.`);
    }
    if (column.type === 'date' && (operator === 'contains' || !DATE_VALUE.test(String(value)))) {
      throw new ToolError('INVALID_INPUT', `"${column.title}" is a date. Compare it with a date like 2026, 2026-03 or 2026-03-31.`);
    }
    return { column, operator, value };
  });

  return {
    measure: query.measure,
    ...(valueColumn ? { valueColumn } : {}),
    groupBy,
    ...(groupBy.type === 'date' ? { interval: query.interval ?? 'month' } : {}),
    filters,
    limit: query.limit ?? DEFAULT_LIMIT
  };
}

/** The columns that must be read to answer a query. */
export function getUsedColumns({ valueColumn, groupBy, filters }: ResolvedQuery): Column[] {
  return Array.from(new Set([groupBy, ...(valueColumn ? [valueColumn] : []), ...filters.map(({ column }) => column)]));
}

function matches(row: Row, { column, operator, value }: ResolvedQuery['filters'][number]): boolean {
  const actual = row[column.name];
  if (actual === undefined || actual === '') {
    return operator === 'notEquals' || (operator === 'equals' && value === BLANK);
  }
  let left: string | number;
  let right: string | number;
  if (column.type === 'number') {
    [left, right] = [Number(actual), Number(value)];
  } else if (column.type === 'date') {
    // Compares as precisely as the value is: "2026-03" covers the whole month.
    right = String(value);
    left = toLocalDate(String(actual)).slice(0, right.length);
  } else {
    [left, right] = [String(actual).toLowerCase(), String(value).toLowerCase()];
  }
  switch (operator) {
    case 'equals':
      return left === right;
    case 'notEquals':
      return left !== right;
    case 'contains':
      return String(left).includes(String(right));
    case 'atLeast':
      return left >= right;
    case 'atMost':
      return left <= right;
  }
}

function aggregate(rows: readonly Row[], { measure, valueColumn }: ResolvedQuery): number | undefined {
  if (!valueColumn) {
    return rows.length;
  }
  const values = rows.map((row) => row[valueColumn.name]).filter((value) => typeof value === 'number') as number[];
  const sum = values.reduce((total, value) => total + value, 0);
  if (measure === 'sum') {
    return sum;
  }
  return values.length > 0 ? sum / values.length : undefined;
}

function toPeriod(date: Date, interval: Interval): { readonly key: string; readonly label: string; readonly start: Date } {
  const year = date.getFullYear();
  const month = date.getMonth();
  switch (interval) {
    case 'day':
      return {
        key: `${year}-${pad(month + 1)}-${pad(date.getDate())}`,
        label: date.toLocaleDateString('en-US', { day: 'numeric', month: 'short', year: 'numeric' }),
        start: new Date(year, month, date.getDate())
      };
    case 'month':
      return {
        key: `${year}-${pad(month + 1)}`,
        label: date.toLocaleDateString('en-US', { month: 'short', year: 'numeric' }),
        start: new Date(year, month, 1)
      };
    case 'quarter': {
      const quarter = Math.floor(month / 3);
      return { key: `${year}-Q${quarter + 1}`, label: `Q${quarter + 1} ${year}`, start: new Date(year, quarter * 3, 1) };
    }
    case 'year':
      return { key: String(year), label: String(year), start: new Date(year, 0, 1) };
  }
}

function nextPeriod(start: Date, interval: Interval): Date {
  const [year, month, day] = [start.getFullYear(), start.getMonth(), start.getDate()];
  switch (interval) {
    case 'day':
      return new Date(year, month, day + 1);
    case 'month':
      return new Date(year, month + 1, 1);
    case 'quarter':
      return new Date(year, month + 3, 1);
    case 'year':
      return new Date(year + 1, 0, 1);
  }
}

function groupByPeriod(rows: readonly Row[], query: ResolvedQuery, interval: Interval): Point[] {
  const dated = rows
    .filter((row) => row[query.groupBy.name])
    .map((row) => ({ row, date: new Date(String(row[query.groupBy.name])) }))
    .sort((a, b) => a.date.getTime() - b.date.getTime());
  if (dated.length === 0) {
    return [];
  }

  const groups = new Map<string, Row[]>();
  for (const { row, date } of dated) {
    const { key } = toPeriod(date, interval);
    const group = groups.get(key);
    if (group) {
      group.push(row);
    } else {
      groups.set(key, [row]);
    }
  }

  // Includes periods without rows, so that gaps in time stay visible.
  const points: Point[] = [];
  const last = dated[dated.length - 1].date;
  let start = toPeriod(dated[0].date, interval).start;
  for (let periods = 0; start <= last; periods++, start = nextPeriod(start, interval)) {
    if (periods === MAX_PERIODS) {
      throw new ToolError('INVALID_INPUT', `That is more than ${MAX_PERIODS} points. Use a longer interval or filter the dates.`);
    }
    const { key, label } = toPeriod(start, interval);
    const group = groups.get(key) ?? [];
    const value = aggregate(group, query);
    if (value !== undefined) {
      points.push({ key, label, value, rows: group.length });
    }
  }
  return points;
}

function groupByValue(rows: readonly Row[], query: ResolvedQuery): Point[] {
  const groups = new Map<string, Row[]>();
  for (const row of rows) {
    const value = row[query.groupBy.name];
    const key = value === undefined || value === '' ? BLANK : String(value);
    const group = groups.get(key);
    if (group) {
      group.push(row);
    } else {
      groups.set(key, [row]);
    }
  }

  const toPoint = (key: string, label: string, group: readonly Row[]): Point | undefined => {
    const value = aggregate(group, query);
    return value === undefined ? undefined : { key, label, value, rows: group.length };
  };
  const points = Array.from(groups, ([key, group]) => toPoint(key, key, group))
    .filter((point): point is Point => point !== undefined)
    .sort((a, b) => b.value - a.value || a.label.localeCompare(b.label));
  if (points.length <= query.limit) {
    return points;
  }

  const rest = points.slice(query.limit);
  const other = toPoint(OTHER_KEY, `Other (${rest.length})`, rest.flatMap(({ key }) => groups.get(key) ?? []));
  return [...points.slice(0, query.limit), ...(other ? [other] : [])];
}

export function runQuery(rows: readonly Row[], query: ResolvedQuery): Point[] {
  const included = rows.filter((row) => query.filters.every((filter) => matches(row, filter)));
  return query.interval ? groupByPeriod(included, query, query.interval) : groupByValue(included, query);
}

const OPERATOR_LABELS: Readonly<Record<Operator, string>> = {
  equals: 'is',
  notEquals: 'is not',
  contains: 'contains',
  atLeast: 'from',
  atMost: 'up to'
};

export function describeMeasure({ measure, valueColumn }: Pick<ResolvedQuery, 'measure' | 'valueColumn'>): string {
  return valueColumn ? `${measure === 'sum' ? 'Total' : 'Average'} ${valueColumn.title}` : 'Number of items';
}

export function describeQuery(query: ResolvedQuery): string {
  return `${describeMeasure(query)} by ${query.interval ?? query.groupBy.title}`;
}

export function describeFilters({ filters }: ResolvedQuery): string {
  return filters.map(({ column, operator, value }) => `${column.title} ${OPERATOR_LABELS[operator]} ${value}`).join(', ');
}
