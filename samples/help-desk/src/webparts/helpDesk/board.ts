import { ToolError } from 'spfx-webmcp';
import type { RequestStore } from './requestList';
import { filterRequests, type HelpRequest, type NewRequest, type RequestChanges, type RequestFilter } from './requests';
import { createSampleRequests } from './sampleRequests';

export interface BoardState {
  readonly phase: 'loading' | 'notSetUp' | 'ready' | 'failed';
  readonly requests: readonly HelpRequest[];
  /** Requests to point out. Everything else is dimmed. */
  readonly highlighted: readonly number[];
  /** What happened last, shown above the board and announced to screen readers. */
  readonly message: string;
}

/**
 * The state behind the board. The web part and the tools share one instance, so whatever an agent does
 * shows up on the page straight away.
 */
export class Board {
  private _state: BoardState = { phase: 'loading', requests: [], highlighted: [], message: '' };
  private readonly _listeners = new Set<() => void>();

  public constructor(
    private readonly _store: RequestStore,
    public readonly currentUser: string
  ) {}

  public readonly getState = (): BoardState => this._state;

  public readonly subscribe = (listener: () => void): (() => void) => {
    this._listeners.add(listener);
    return () => this._listeners.delete(listener);
  };

  public async refresh(): Promise<void> {
    try {
      await this._load();
      this._set({ highlighted: [], message: '' });
    } catch (error) {
      this._set({ phase: 'failed' });
      throw error;
    }
  }

  /** Reads the latest requests for a tool. */
  public async read(): Promise<readonly HelpRequest[]> {
    await this._load();
    this._assertReady();
    return this._state.requests;
  }

  public async find(filter: RequestFilter): Promise<HelpRequest[]> {
    const matches = filterRequests(await this.read(), filter);
    this._set({
      highlighted: matches.map(({ id }) => id),
      message: matches.length === 1 ? '1 request matches' : `${matches.length} requests match`
    });
    return matches;
  }

  public async get(id: number): Promise<HelpRequest> {
    await this.read();
    return this._store.get(id);
  }

  public async add(request: NewRequest): Promise<HelpRequest> {
    const added = await this._store.add(request);
    this._set({
      requests: [added, ...this._state.requests],
      highlighted: [added.id],
      message: `Added "${added.title}"`
    });
    return added;
  }

  /** `version` is the one the person or agent saw, so that a newer change by someone else is not overwritten. */
  public async update(id: number, changes: RequestChanges, version: string | undefined): Promise<HelpRequest> {
    const updated = await this._store.update(id, changes, version);
    this._set({
      requests: this._state.requests.map((request) => (request.id === id ? updated : request)),
      highlighted: [id],
      message: `Updated "${updated.title}"`
    });
    return updated;
  }

  public clearHighlight(): void {
    this._set({ highlighted: [], message: '' });
  }

  public async setUp(): Promise<void> {
    await this._store.setUp(createSampleRequests(new Date()));
    await this.refresh();
  }

  public async reset(): Promise<void> {
    await this._store.reset(createSampleRequests(new Date()));
    await this.refresh();
  }

  private async _load(): Promise<void> {
    const requests = await this._store.load();
    this._set(requests ? { phase: 'ready', requests } : { phase: 'notSetUp', requests: [] });
  }

  private _assertReady(): void {
    if (this._state.phase !== 'ready') {
      throw new ToolError('NOT_FOUND', 'The demo is not set up. Ask the user to choose "Set up demo" on the page.');
    }
  }

  private _set(changes: Partial<BoardState>): void {
    this._state = { ...this._state, ...changes };
    this._listeners.forEach((listener) => listener());
  }
}
