import type { NewRequest } from './requests';

type Sample = Omit<NewRequest, 'reportedOn' | 'resolvedOn'> & {
  readonly reportedDaysAgo: number;
  readonly resolvedDaysAgo?: number;
};

const SAMPLES: readonly Sample[] = [
  { title: 'Badge reader rejects new starters', details: 'Three people who joined on Monday cannot open the main door.', location: 'Main entrance', priority: 'Urgent', status: 'New', assignee: '', reportedDaysAgo: 1 },
  { title: 'Water leaking under the kitchen sink', details: 'There is a bucket under it for now.', location: 'Kitchen, floor 2', priority: 'Urgent', status: 'New', assignee: '', reportedDaysAgo: 0.2 },
  { title: 'Second monitor flickers', details: 'It goes black for a second every few minutes.', location: 'Desk 2-14', priority: 'Normal', status: 'New', assignee: '', reportedDaysAgo: 2 },
  { title: 'Order more whiteboard pens', details: 'Only the yellow ones still write.', location: 'Room 112', priority: 'Low', status: 'New', assignee: '', reportedDaysAgo: 4 },
  { title: 'Wi-Fi drops during video calls', details: 'Happens most afternoons. Desks near the window are fine.', location: 'Room 310', priority: 'Urgent', status: 'In progress', assignee: 'Jordan Lee', reportedDaysAgo: 3 },
  { title: 'Standing desk stuck at full height', details: 'The buttons light up, but nothing moves.', location: 'Desk 3-02', priority: 'Normal', status: 'In progress', assignee: 'Avery Chen', reportedDaysAgo: 9 },
  { title: 'Printer jams on double-sided pages', details: 'Fixed by replacing the rear roller.', location: 'Print room, floor 1', priority: 'Normal', status: 'Done', assignee: 'Avery Chen', reportedDaysAgo: 6, resolvedDaysAgo: 2 },
  { title: 'Projector remote needs batteries', details: 'New batteries fitted, with spares in the drawer.', location: 'Room 118', priority: 'Low', status: 'Done', assignee: 'Jordan Lee', reportedDaysAgo: 12, resolvedDaysAgo: 10 }
];

const DAY = 24 * 60 * 60 * 1000;

/** Made-up requests, dated relative to now so "this week" always has something in it. */
export function createSampleRequests(now: Date): NewRequest[] {
  const daysAgo = (days: number): string => new Date(now.getTime() - days * DAY).toISOString();
  return SAMPLES.map(({ reportedDaysAgo, resolvedDaysAgo, ...request }) => ({
    ...request,
    reportedOn: daysAgo(reportedDaysAgo),
    ...(resolvedDaysAgo === undefined ? {} : { resolvedOn: daysAgo(resolvedDaysAgo) })
  }));
}
