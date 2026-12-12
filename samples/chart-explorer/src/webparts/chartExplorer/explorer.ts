import { ToolError } from 'spfx-webmcp';
import type { Column, DataProvider, Source } from './data';
import { describeFilters, describeQuery, getUsedColumns, resolveQuery, runQuery, type ChartQuery, type Point, type ResolvedQuery } from './query';
import { SAMPLE_SOURCE } from './sampleData';

export type ChartType = 'bars' | 'line';

export interface ChartRequest extends ChartQuery {
  /** Id or title. Defaults to the source on screen. */
  readonly source?: string;
  readonly type?: ChartType;
  readonly title?: string;
}

export interface Note {
  readonly point: string;
  readonly text: string;
}

export interface Chart {
  readonly source: Source;
  readonly columns: readonly Column[];
  readonly query: ResolvedQuery;
  readonly type: ChartType;
  readonly title: string;
  readonly points: readonly Point[];
  readonly isComplete: boolean;
}

export interface ExplorerState {
  readonly sources: readonly Source[];
  readonly chart?: Chart;
  /** Key of the point the user clicked. */
  readonly selected?: string;
  readonly notes: readonly Note[];
  readonly isLoading: boolean;
}

/** What an agent needs to know about the chart on screen. */
export interface ChartView {
  readonly source: string;
  readonly title: string;
  readonly shows: string;
  readonly filters?: string;
  readonly points: readonly Point[];
  /** The point the user clicked, which is usually what "this one" refers to. */
  readonly selectedByUser?: Point;
  readonly notes: readonly Note[];
  readonly warning?: string;
}

const MAX_NOTES = 5;

const START: ChartRequest = { source: SAMPLE_SOURCE.id, measure: 'sum', valueColumn: 'Revenue', groupBy: 'Date' };

/**
 * The chart on screen. The web part and the tools share one instance: what an agent shows appears on the
 * page, and what the user clicks is visible to the agent.
 */
export class Explorer {
  private _state: ExplorerState = { sources: [SAMPLE_SOURCE], notes: [], isLoading: false };
  private readonly _listeners = new Set<() => void>();
  private _latest = 0;

  public constructor(private readonly _provider: DataProvider) {}

  public readonly getState = (): ExplorerState => this._state;

  public readonly subscribe = (listener: () => void): (() => void) => {
    this._listeners.add(listener);
    return () => this._listeners.delete(listener);
  };

  public async start(): Promise<void> {
    await Promise.all([this.show(START), this.loadSources()]);
  }

  /** Changes part of the chart on screen, and keeps its filters. */
  public async change(changes: Partial<ChartRequest>): Promise<void> {
    const { chart } = this._state;
    if (!chart) {
      return;
    }
    const { measure, valueColumn, groupBy, filters, limit } = chart.query;
    await this.show({
      source: chart.source.id,
      measure,
      valueColumn: valueColumn?.name,
      groupBy: groupBy.name,
      filters: filters.map(({ column, operator, value }) => ({ column: column.name, operator, value })),
      limit,
      ...changes
    });
  }

  /** Shows a first chart of another source: the number of items by the first text column, or else by date. */
  public async open(sourceId: string): Promise<void> {
    if (sourceId === SAMPLE_SOURCE.id) {
      await this.show(START);
      return;
    }
    const columns = await this._provider.getColumns(sourceId);
    const groupBy = columns.find(({ type, name }) => type === 'text' && name !== 'Title') ?? columns.find(({ type }) => type === 'date');
    if (!groupBy) {
      throw new ToolError('INVALID_REQUEST', 'This list has no columns to make a chart from.');
    }
    await this.show({ source: sourceId, measure: 'count', groupBy: groupBy.name });
  }

  public async loadSources(): Promise<readonly Source[]> {
    const sources = await this._provider.getSources();
    this._set({ sources });
    return sources;
  }

  public getColumns(source: Source): Promise<readonly Column[]> {
    return this._provider.getColumns(source.id);
  }

  public async findSource(idOrTitle: string | undefined): Promise<Source> {
    if (idOrTitle === undefined) {
      return this._state.chart?.source ?? SAMPLE_SOURCE;
    }
    const wanted = idOrTitle.trim().toLowerCase();
    const find = (sources: readonly Source[]): Source | undefined =>
      sources.find(({ id, title }) => id.toLowerCase() === wanted || title.toLowerCase() === wanted);
    const source = find(this._state.sources) ?? find(await this.loadSources());
    if (!source) {
      throw new ToolError(
        'NOT_FOUND',
        `There is no data called "${idOrTitle}". Available: ${this._state.sources.map(({ title }) => title).join(', ')}.`
      );
    }
    return source;
  }

  public async show(request: ChartRequest): Promise<ChartView> {
    const ticket = ++this._latest;
    this._set({ isLoading: true });
    try {
      const source = await this.findSource(request.source);
      const columns = await this._provider.getColumns(source.id);
      const query = resolveQuery(columns, request);
      if (request.type === 'line' && !query.interval) {
        throw new ToolError('INVALID_INPUT', 'A line needs a date column in groupBy. Use bars for other columns.');
      }
      const { rows, isComplete } = await this._provider.getRows(source.id, getUsedColumns(query));
      const chart: Chart = {
        source,
        columns,
        query,
        type: request.type ?? (query.interval ? 'line' : 'bars'),
        title: request.title?.trim() || describeQuery(query),
        points: runQuery(rows, query),
        isComplete
      };
      if (ticket !== this._latest) {
        throw new ToolError('CANCELLED', 'Another chart was requested in the meantime.');
      }
      this._set({ chart, selected: undefined, notes: [] });
      return this.getView();
    } finally {
      if (ticket === this._latest) {
        this._set({ isLoading: false });
      }
    }
  }

  public getView(): ChartView {
    const { chart, selected, notes } = this._state;
    if (!chart) {
      throw new ToolError('NOT_FOUND', 'There is no chart on screen yet.');
    }
    const filters = describeFilters(chart.query);
    const selectedPoint = chart.points.find(({ key }) => key === selected);
    return {
      source: chart.source.title,
      title: chart.title,
      shows: describeQuery(chart.query),
      ...(filters ? { filters } : {}),
      points: chart.points,
      ...(selectedPoint ? { selectedByUser: selectedPoint } : {}),
      notes,
      ...(chart.isComplete ? {} : { warning: 'The list is too long to read completely, so these figures are not the full totals.' })
    };
  }

  /** Selects a point, or clears the selection when it is selected already. */
  public select(key: string): void {
    this._set({ selected: this._state.selected === key ? undefined : key });
  }

  /** Pins a note to a point, replacing an earlier note on it. */
  public addNote(pointNameOrKey: string, text: string): ChartView {
    const { points } = this.getView();
    const wanted = pointNameOrKey.trim().toLowerCase();
    const point = points.find(({ key, label }) => key.toLowerCase() === wanted || label.toLowerCase() === wanted);
    if (!point) {
      throw new ToolError('NOT_FOUND', `"${pointNameOrKey}" is not on the chart. Points: ${points.map(({ label }) => label).join(', ')}.`);
    }
    const others = this._state.notes.filter((note) => note.point !== point.key);
    if (others.length >= MAX_NOTES) {
      throw new ToolError('INVALID_INPUT', `A chart can have ${MAX_NOTES} notes. Show the chart again to start over.`);
    }
    this._set({ notes: [...others, { point: point.key, text: text.trim() }] });
    return this.getView();
  }

  public clearNotes(): void {
    this._set({ notes: [] });
  }

  private _set(changes: Partial<ExplorerState>): void {
    this._state = { ...this._state, ...changes };
    this._listeners.forEach((listener) => listener());
  }
}
