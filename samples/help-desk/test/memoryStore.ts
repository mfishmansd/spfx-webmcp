import { ToolError } from 'spfx-webmcp';
import type { RequestStore } from '../src/webparts/helpDesk/requestList';
import type { HelpRequest, NewRequest, RequestChanges } from '../src/webparts/helpDesk/requests';

export class MemoryStore implements RequestStore {
  private _nextId = 1;
  private _nextVersion = 1;

  public constructor(public requests: HelpRequest[] | undefined = undefined) {}

  public async load(): Promise<HelpRequest[] | undefined> {
    return this.requests && [...this.requests];
  }

  public async get(id: number): Promise<HelpRequest> {
    const request = this.requests?.find((candidate) => candidate.id === id);
    if (!request) {
      throw new ToolError('NOT_FOUND', 'That request does not exist.');
    }
    return request;
  }

  public async add(request: NewRequest): Promise<HelpRequest> {
    const added = { ...request, id: this._nextId++, version: `"${this._nextVersion++}"` };
    this.requests = [added, ...(this.requests ?? [])];
    return added;
  }

  public async update(id: number, changes: RequestChanges, version: string | undefined): Promise<HelpRequest> {
    const current = await this.get(id);
    if (current.version !== version) {
      throw new ToolError('CONFLICT', 'The request may have changed in the meantime.');
    }
    const updated = { ...current, ...changes, version: `"${this._nextVersion++}"` };
    this.requests = this.requests?.map((request) => (request.id === id ? updated : request));
    return updated;
  }

  public async setUp(samples: readonly NewRequest[]): Promise<void> {
    this.requests = [];
    for (const sample of samples) {
      await this.add(sample);
    }
  }

  public reset(samples: readonly NewRequest[]): Promise<void> {
    return this.setUp(samples);
  }
}
