import * as React from 'react';
import { DefaultButton, Dropdown, Link, makeStyles, MessageBar, MessageBarType, Spinner, Stack, Text } from '@fluentui/react';
import { ToolError } from 'spfx-webmcp';
import { ChartPlot } from './ChartPlot';
import type { Chart, Explorer, Note } from './explorer';
import { describeFilters, describeMeasure } from './query';
import { formatValue } from './scale';

const COUNT = 'count';

const useStyles = makeStyles((theme) => ({
  // Keeps the previous chart in place while the next one loads.
  chart: { transition: 'opacity 0.2s' },
  loading: { opacity: 0.5 },
  notes: { margin: 0, paddingLeft: 24, color: theme.palette.neutralPrimary, font: `14px/22px ${theme.fonts.medium.fontFamily}` },
  table: {
    borderCollapse: 'collapse',
    font: `14px/20px ${theme.fonts.medium.fontFamily}`,
    color: theme.palette.neutralPrimary,
    'th, td': { textAlign: 'left', padding: '6px 24px 6px 0', borderBottom: `1px solid ${theme.palette.neutralLight}` },
    'th:not(:first-child), td:not(:first-child)': { textAlign: 'right', fontVariantNumeric: 'tabular-nums' }
  }
}));

export function ChartExplorer({ explorer }: { readonly explorer: Explorer }): React.ReactElement {
  const styles = useStyles();
  const { sources, chart, selected, notes, isLoading } = React.useSyncExternalStore(explorer.subscribe, explorer.getState);
  const [error, setError] = React.useState<string | undefined>();
  const [isTable, setIsTable] = React.useState(false);

  const run = React.useCallback((action: () => Promise<unknown>): void => {
    setError(undefined);
    action().catch((reason: Error) => {
      // The agent or the user asked for another chart before this one was ready.
      if (!(reason instanceof ToolError && reason.code === 'CANCELLED')) {
        setError(reason.message);
      }
    });
  }, []);

  React.useEffect(() => run(() => explorer.start()), [explorer, run]);

  const filters = chart && describeFilters(chart.query);
  const selectedPoint = chart?.points.find(({ key }) => key === selected);

  return (
    <Stack tokens={{ childrenGap: 12 }}>
      {chart && <Controls chart={chart} sources={sources} explorer={explorer} run={run} />}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      {!chart && isLoading && <Spinner label="Loading chart" />}

      {chart && (
        <Stack tokens={{ childrenGap: 8 }} className={`${styles.chart} ${isLoading ? styles.loading : ''}`}>
          <Stack horizontal horizontalAlign="space-between" verticalAlign="start" tokens={{ childrenGap: 8 }}>
            <div role="status">
              <Text variant="xLarge" as="h2" block styles={{ root: { margin: 0 } }}>
                {chart.title}
              </Text>
              <Text variant="small">
                {chart.source.title}
                {filters && (
                  <>
                    {`. Only where ${filters}. `}
                    <Link onClick={() => run(() => explorer.change({ filters: [] }))}>Clear filters</Link>
                  </>
                )}
              </Text>
            </div>
            <DefaultButton text={isTable ? 'Show chart' : 'Show table'} onClick={() => setIsTable(!isTable)} />
          </Stack>

          {!chart.isComplete && (
            <MessageBar messageBarType={MessageBarType.warning}>
              This list is too long to read completely, so these figures are not the full totals.
            </MessageBar>
          )}

          {chart.points.length === 0 && <Text>Nothing matches.</Text>}
          {chart.points.length > 0 &&
            (isTable ? (
              <PointTable chart={chart} notes={notes} />
            ) : (
              <ChartPlot
                title={chart.title}
                type={chart.type}
                isTime={chart.query.interval !== undefined}
                points={chart.points}
                notes={notes}
                selected={selected}
                onSelect={(key) => explorer.select(key)}
              />
            ))}

          {notes.length > 0 && (
            <div>
              <ol className={styles.notes} aria-label="Notes">
                {notes.map(({ point, text }) => (
                  <li key={point}>
                    <strong>{chart.points.find(({ key }) => key === point)?.label}:</strong> {text}
                  </li>
                ))}
              </ol>
              <Text variant="small">
                <Link onClick={() => explorer.clearNotes()}>Clear notes</Link>
              </Text>
            </div>
          )}
          <Text variant="small">
            {selectedPoint
              ? `${selectedPoint.label} is selected. Ask your agent about "this one".`
              : 'Select a point, then ask your agent about it.'}
          </Text>
        </Stack>
      )}
    </Stack>
  );
}

interface ControlsProps {
  readonly chart: Chart;
  readonly sources: readonly { readonly id: string; readonly title: string }[];
  readonly explorer: Explorer;
  readonly run: (action: () => Promise<unknown>) => void;
}

function Controls({ chart, sources, explorer, run }: ControlsProps): React.ReactElement {
  const { query, columns, source } = chart;
  const measures = [
    { key: COUNT, text: describeMeasure({ measure: 'count' }) },
    ...columns
      .filter(({ type }) => type === 'number')
      .flatMap((column) =>
        (['sum', 'average'] as const).map((measure) => ({
          key: `${measure}:${column.name}`,
          text: describeMeasure({ measure, valueColumn: column })
        }))
      )
  ];
  return (
    <Stack horizontal wrap tokens={{ childrenGap: 12 }}>
      <Dropdown
        label="Data"
        selectedKey={source.id}
        options={sources.map(({ id, title }) => ({ key: id, text: title }))}
        onChange={(_, option) => option && run(() => explorer.open(String(option.key)))}
        styles={{ dropdown: { width: 240 } }}
      />
      <Dropdown
        label="Show"
        selectedKey={query.valueColumn ? `${query.measure}:${query.valueColumn.name}` : COUNT}
        options={measures}
        onChange={(_, option) => {
          const measure = measures.find(({ key }) => key === option?.key);
          if (measure) {
            const [kind, valueColumn] = measure.key.split(':');
            run(() => explorer.change({ measure: kind as 'count' | 'sum' | 'average', valueColumn }));
          }
        }}
        styles={{ dropdown: { width: 200 } }}
      />
      <Dropdown
        label="By"
        selectedKey={query.groupBy.name}
        options={columns.filter(({ type }) => type !== 'number').map(({ name, title }) => ({ key: name, text: title }))}
        onChange={(_, option) => option && run(() => explorer.change({ groupBy: String(option.key) }))}
        styles={{ dropdown: { width: 200 } }}
      />
    </Stack>
  );
}

function PointTable({ chart, notes }: { readonly chart: Chart; readonly notes: readonly Note[] }): React.ReactElement {
  const styles = useStyles();
  return (
    <div style={{ overflowX: 'auto' }}>
      <table className={styles.table}>
        <thead>
          <tr>
            <th scope="col">{chart.query.groupBy.title}</th>
            <th scope="col">{describeMeasure(chart.query)}</th>
            <th scope="col">Rows</th>
          </tr>
        </thead>
        <tbody>
          {chart.points.map(({ key, label, value, rows }) => {
            const note = notes.findIndex(({ point }) => point === key);
            return (
              <tr key={key}>
                <td>{note >= 0 ? `${label} (note ${note + 1})` : label}</td>
                <td>{formatValue(value)}</td>
                <td>{formatValue(rows)}</td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}
