import * as React from 'react';
import {
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  Link,
  makeStyles,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Spinner,
  Stack,
  Text
} from '@fluentui/react';
import type { Board } from './board';
import { STATUSES, type HelpRequest, type Status } from './requests';

const NEXT_STEP: Readonly<Record<Status, { readonly label: string; readonly status: Status }>> = {
  New: { label: 'Start', status: 'In progress' },
  'In progress': { label: 'Finish', status: 'Done' },
  Done: { label: 'Reopen', status: 'New' }
};

const useStyles = makeStyles((theme) => ({
  columns: { display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: 16, alignItems: 'start' },
  column: { background: theme.palette.neutralLighter, borderRadius: 4, padding: 12 },
  list: { listStyle: 'none', margin: 0, padding: 0 },
  card: {
    background: theme.palette.white,
    border: `1px solid ${theme.palette.neutralLight}`,
    borderRadius: 4,
    padding: 12,
    marginTop: 8,
    overflowWrap: 'anywhere',
    transition: 'opacity 0.3s, box-shadow 0.3s'
  },
  highlighted: { boxShadow: `0 0 0 3px ${theme.palette.themePrimary}` },
  dimmed: { opacity: 0.45 },
  urgent: { color: theme.semanticColors.errorText, fontWeight: 600 },
  // Keeps the board from moving when a message appears.
  message: { minHeight: 24 }
}));

function daysSince(date: string): string {
  const days = Math.floor((Date.now() - Date.parse(date)) / (24 * 60 * 60 * 1000));
  if (!(days > 0)) {
    return 'today';
  }
  return days === 1 ? 'yesterday' : `${days} days ago`;
}

export function HelpDesk({ board }: { readonly board: Board }): React.ReactElement {
  const styles = useStyles();
  const { phase, requests, highlighted, message } = React.useSyncExternalStore(board.subscribe, board.getState);
  const [isBusy, setIsBusy] = React.useState(false);
  const [error, setError] = React.useState<string | undefined>();
  const [isResetOpen, setIsResetOpen] = React.useState(false);

  const run = React.useCallback((action: () => Promise<unknown>): void => {
    setIsBusy(true);
    setError(undefined);
    action()
      .catch((reason: Error) => setError(reason.message))
      .finally(() => setIsBusy(false));
  }, []);

  React.useEffect(() => run(() => board.refresh()), [board, run]);

  return (
    <Stack tokens={{ childrenGap: 12 }}>
      <Stack horizontal wrap horizontalAlign="space-between" verticalAlign="center" tokens={{ childrenGap: 8 }}>
        <Text variant="xLarge" as="h2">
          Help desk
        </Text>
        {phase === 'ready' && (
          <Stack horizontal tokens={{ childrenGap: 8 }}>
            <DefaultButton text="Refresh" disabled={isBusy} onClick={() => run(() => board.refresh())} />
            <DefaultButton text="Reset demo" disabled={isBusy} onClick={() => setIsResetOpen(true)} />
          </Stack>
        )}
      </Stack>

      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      {phase === 'loading' && <Spinner label="Loading requests" />}
      {phase === 'failed' && (
        <DefaultButton text="Try again" disabled={isBusy} onClick={() => run(() => board.refresh())} styles={{ root: { alignSelf: 'flex-start' } }} />
      )}
      {phase === 'notSetUp' && (
        <>
          <Text>
            This demo keeps made-up requests in a list on this site. Setting it up creates the list &quot;Help Desk
            Demo&quot;.
          </Text>
          <PrimaryButton
            text={isBusy ? 'Setting up…' : 'Set up demo'}
            disabled={isBusy}
            onClick={() => run(() => board.setUp())}
            styles={{ root: { alignSelf: 'flex-start' } }}
          />
        </>
      )}

      {phase === 'ready' && (
        <>
          <div role="status" className={styles.message}>
            {message && (
              <Text>
                {message}. <Link onClick={() => board.clearHighlight()}>Show all</Link>
              </Text>
            )}
          </div>
          <div className={styles.columns}>
            {STATUSES.map((status) => {
              const inColumn = requests.filter((request) => request.status === status);
              return (
                <section key={status} className={styles.column} aria-label={status}>
                  <Text variant="mediumPlus" as="h3" styles={{ root: { margin: 0 } }}>
                    {status} ({inColumn.length})
                  </Text>
                  <ul className={styles.list}>
                    {inColumn.map((request) => (
                      <Card
                        key={request.id}
                        request={request}
                        emphasis={
                          highlighted.length === 0 ? undefined : highlighted.includes(request.id) ? 'highlighted' : 'dimmed'
                        }
                        isBusy={isBusy}
                        onMove={(next) => run(() => board.update(request.id, { status: next }, request.version))}
                      />
                    ))}
                  </ul>
                </section>
              );
            })}
          </div>
        </>
      )}

      <Dialog
        hidden={!isResetOpen}
        onDismiss={() => setIsResetOpen(false)}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Reset the demo?',
          subText:
            'This moves every request in "Help Desk Demo" to the recycle bin and adds the original made-up requests again.'
        }}
      >
        <DialogFooter>
          <PrimaryButton
            text="Reset"
            onClick={() => {
              setIsResetOpen(false);
              run(() => board.reset());
            }}
          />
          <DefaultButton text="Cancel" onClick={() => setIsResetOpen(false)} />
        </DialogFooter>
      </Dialog>
    </Stack>
  );
}

interface CardProps {
  readonly request: HelpRequest;
  readonly emphasis: 'highlighted' | 'dimmed' | undefined;
  readonly isBusy: boolean;
  readonly onMove: (status: Status) => void;
}

function Card({ request, emphasis, isBusy, onMove }: CardProps): React.ReactElement {
  const styles = useStyles();
  const next = NEXT_STEP[request.status];
  return (
    <li
      className={`${styles.card} ${emphasis ? styles[emphasis] : ''}`}
      aria-current={emphasis === 'highlighted' ? true : undefined}
    >
      <Stack tokens={{ childrenGap: 4 }}>
        <Text styles={{ root: { fontWeight: 600 } }}>{request.title}</Text>
        <Text variant="small">{request.details}</Text>
        <Text variant="small">
          {request.location && `${request.location} · `}
          <span className={request.priority === 'Urgent' ? styles.urgent : undefined}>{request.priority}</span>
          {` · ${daysSince(request.reportedOn)}`}
        </Text>
        <Stack horizontal horizontalAlign="space-between" verticalAlign="center">
          <Text variant="small">{request.assignee || 'Unassigned'}</Text>
          <Text variant="small">
            <Link disabled={isBusy} aria-label={`${next.label}: ${request.title}`} onClick={() => onMove(next.status)}>
              {next.label}
            </Link>
          </Text>
        </Stack>
      </Stack>
    </li>
  );
}
