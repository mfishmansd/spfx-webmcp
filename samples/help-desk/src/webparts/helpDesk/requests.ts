export const STATUSES = ['New', 'In progress', 'Done'] as const;
export const PRIORITIES = ['Low', 'Normal', 'Urgent'] as const;

export type Status = (typeof STATUSES)[number];
export type Priority = (typeof PRIORITIES)[number];

export interface HelpRequest {
  readonly id: number;
  readonly title: string;
  readonly details: string;
  readonly location: string;
  readonly priority: Priority;
  readonly status: Status;
  /** Display name, or empty when nobody has taken the request. */
  readonly assignee: string;
  /** ISO 8601. */
  readonly reportedOn: string;
  readonly resolvedOn?: string;
  /** SharePoint's version (ETag) of the item. An update names it, so that it cannot overwrite a newer change. */
  readonly version?: string;
}

export type NewRequest = Omit<HelpRequest, 'id' | 'version'>;
export type RequestChanges = Partial<Pick<HelpRequest, 'status' | 'priority' | 'assignee'>>;

export interface RequestFilter {
  readonly text?: string;
  readonly status?: Status;
  readonly openOnly?: boolean;
  readonly priority?: Priority;
  /** Display name, or an empty string for unassigned requests. */
  readonly assignee?: string;
}

export interface Summary {
  readonly days: number;
  readonly reported: number;
  readonly resolved: number;
  readonly open: number;
  readonly openByPriority: Readonly<Record<Priority, number>>;
  readonly urgentUnassigned: readonly { readonly id: number; readonly title: string }[];
  readonly oldestOpen?: { readonly id: number; readonly title: string; readonly reportedOn: string };
}

const DAY = 24 * 60 * 60 * 1000;

export function filterRequests(requests: readonly HelpRequest[], filter: RequestFilter): HelpRequest[] {
  const words = (filter.text ?? '').toLowerCase().split(/\s+/).filter(Boolean);
  return requests.filter((request) => {
    const content = `${request.title} ${request.details} ${request.location}`.toLowerCase();
    return (
      words.every((word) => content.includes(word)) &&
      (filter.status === undefined || request.status === filter.status) &&
      (!filter.openOnly || request.status !== 'Done') &&
      (filter.priority === undefined || request.priority === filter.priority) &&
      (filter.assignee === undefined || request.assignee.toLowerCase() === filter.assignee.toLowerCase())
    );
  });
}

export function summarize(requests: readonly HelpRequest[], days: number, now: Date): Summary {
  const since = now.getTime() - days * DAY;
  const open = requests.filter((request) => request.status !== 'Done');
  const oldest = [...open].sort((a, b) => a.reportedOn.localeCompare(b.reportedOn))[0];
  const countOpen = (priority: Priority): number => open.filter((request) => request.priority === priority).length;

  return {
    days,
    reported: requests.filter((request) => Date.parse(request.reportedOn) >= since).length,
    resolved: requests.filter((request) => request.resolvedOn && Date.parse(request.resolvedOn) >= since).length,
    open: open.length,
    openByPriority: { Low: countOpen('Low'), Normal: countOpen('Normal'), Urgent: countOpen('Urgent') },
    urgentUnassigned: open
      .filter((request) => request.priority === 'Urgent' && !request.assignee)
      .map(({ id, title }) => ({ id, title })),
    ...(oldest ? { oldestOpen: { id: oldest.id, title: oldest.title, reportedOn: oldest.reportedOn } } : {})
  };
}
