export type ColumnType = 'text' | 'number' | 'date';

export interface Column {
  readonly name: string;
  readonly title: string;
  readonly type: ColumnType;
}

export interface Source {
  readonly id: string;
  readonly title: string;
}

/** Dates are ISO 8601 strings. Missing values are `undefined`. */
export type Row = Readonly<Record<string, string | number | undefined>>;

export interface Rows {
  readonly rows: readonly Row[];
  /** False when the source has more rows than were read. */
  readonly isComplete: boolean;
}

/** Where chart data comes from. An interface so that tests do not need SharePoint. */
export interface DataProvider {
  getSources(): Promise<readonly Source[]>;
  getColumns(sourceId: string): Promise<readonly Column[]>;
  getRows(sourceId: string, columns: readonly Column[]): Promise<Rows>;
}
