import { ToolError } from 'spfx-webmcp';
import type { RequestStore } from '../src/webparts/helpDesk/requestList';
import type { HelpRequest, NewRequest, RequestChanges } from '../src/webparts/helpDesk/requests';

export class MemoryStore implements RequestStore {
  private _nextId = 1;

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
    const added = { ...request, id: this._nextId++ };
    this.requests = [added, ...(this.requests ?? [])];
    return added;
  }

  public async update(id: number, changes: RequestChanges): Promise<HelpRequest> {
    const updated = { ...(await this.get(id)), ...changes };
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
