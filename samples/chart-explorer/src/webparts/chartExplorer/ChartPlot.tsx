import * as React from 'react';
import { makeStyles, useTheme } from '@fluentui/react';
import type { ChartType, Note } from './explorer';
import type { Point } from './query';
import { formatTicks, formatValue, getTicks } from './scale';

const DEFAULT_WIDTH = 640;
const PLOT_HEIGHT = 260;
const MAX_BAR = 24;
const ROW_HEIGHT = 36;
const MARGIN = { top: 28, right: 64, bottom: 28, left: 52 };

interface Mark {
  readonly point: Point;
  /** Where the value is: the data end of a bar, or the point on a line. */
  readonly x: number;
  readonly y: number;
  /** The area that reacts to the pointer, which is larger than the mark. */
  readonly hit: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
  readonly bar?: string;
}

interface Layout {
  readonly height: number;
  readonly marks: readonly Mark[];
}

export interface ChartPlotProps {
  readonly title: string;
  readonly type: ChartType;
  /** True when the points are periods, which run from left to right. */
  readonly isTime: boolean;
  readonly points: readonly Point[];
  readonly notes: readonly Note[];
  readonly selected: string | undefined;
  readonly onSelect: (key: string) => void;
}

const useStyles = makeStyles((theme) => ({
  root: { position: 'relative', fontFamily: theme.fonts.medium.fontFamily },
  point: { cursor: 'pointer', outline: 'none', '&:focus-visible .focus': { stroke: theme.semanticColors.focusBorder } },
  tooltip: {
    position: 'absolute',
    pointerEvents: 'none',
    whiteSpace: 'nowrap',
    padding: '6px 10px',
    borderRadius: 4,
    background: theme.palette.white,
    color: theme.palette.neutralPrimary,
    boxShadow: theme.effects.elevation8,
    fontSize: 12,
    zIndex: 1
  },
  tooltipValue: { display: 'block', fontSize: 14, fontWeight: 600 }
}));

function useWidth(): readonly [React.RefObject<HTMLDivElement>, number] {
  const ref = React.useRef<HTMLDivElement>(null);
  const [width, setWidth] = React.useState(DEFAULT_WIDTH);
  React.useEffect(() => {
    if (!ref.current || typeof ResizeObserver === 'undefined') {
      return undefined;
    }
    const observer = new ResizeObserver(([entry]) => setWidth(Math.max(280, Math.floor(entry.contentRect.width))));
    observer.observe(ref.current);
    return () => observer.disconnect();
  }, []);
  return [ref, width];
}

/** A bar with rounded corners at its data end and square corners at the baseline. */
function columnPath(x: number, width: number, base: number, end: number): string {
  const radius = Math.min(4, Math.abs(end - base), width / 2);
  const inward = end < base ? radius : -radius;
  return `M${x},${base}V${end + inward}Q${x},${end} ${x + radius},${end}H${x + width - radius}Q${x + width},${end} ${x + width},${end + inward}V${base}Z`;
}

function rowPath(y: number, height: number, base: number, end: number): string {
  const radius = Math.min(4, Math.abs(end - base), height / 2);
  const inward = end > base ? -radius : radius;
  return `M${base},${y}H${end + inward}Q${end},${y} ${end},${y + radius}V${y + height - radius}Q${end},${y + height} ${end + inward},${y + height}H${base}Z`;
}

const clip = (text: string, width: number): string => {
  const length = Math.floor(width / 7);
  return text.length > length ? `${text.slice(0, length - 1)}…` : text;
};

export function ChartPlot(props: ChartPlotProps): React.ReactElement {
  const { title, type, isTime, points, notes, selected, onSelect } = props;
  const styles = useStyles();
  const { palette, semanticColors } = useTheme();
  const [ref, width] = useWidth();
  const [active, setActive] = React.useState<string | undefined>();

  const ticks = getTicks(points.map(({ value }) => value));
  const tickLabels = formatTicks(ticks);
  const [low, high] = [ticks[0], ticks[ticks.length - 1]];
  const labelWidth = isTime ? MARGIN.left : Math.min(180, width * 0.32);
  const right = width - MARGIN.right;
  const step = (right - labelWidth) / Math.max(1, points.length);
  const toX = (value: number): number => labelWidth + ((value - low) / (high - low)) * (right - labelWidth);
  const toY = (value: number): number => MARGIN.top + ((high - value) / (high - low)) * PLOT_HEIGHT;

  const { height, marks }: Layout = isTime
    ? {
        height: MARGIN.top + PLOT_HEIGHT + MARGIN.bottom,
        marks: points.map((point, index) => {
          const x = labelWidth + (index + 0.5) * step;
          const y = toY(point.value);
          const bar = Math.max(1, Math.min(MAX_BAR, step - 2));
          return {
            point,
            x,
            y,
            hit: { x: x - step / 2, y: MARGIN.top, width: step, height: PLOT_HEIGHT },
            ...(type === 'bars' ? { bar: columnPath(x - bar / 2, bar, toY(0), y) } : {})
          };
        })
      }
    : {
        height: points.length * ROW_HEIGHT + 8,
        marks: points.map((point, index) => {
          const y = index * ROW_HEIGHT + ROW_HEIGHT / 2 + 4;
          const x = toX(point.value);
          return {
            point,
            x,
            y,
            hit: { x: 0, y: y - ROW_HEIGHT / 2, width, height: ROW_HEIGHT },
            bar: rowPath(y - 10, 20, toX(0), x)
          };
        })
      };

  const activeMark = marks.find(({ point }) => point.key === active);
  // Every label needs about 64 pixels.
  const labelEvery = Math.max(1, Math.ceil(64 / step));
  const lastMark = marks[marks.length - 1];

  return (
    <div ref={ref} className={styles.root}>
      <svg width={width} height={height} role="group" aria-label={title} fontSize={12} style={{ display: 'block' }}>
        {isTime ? (
          ticks.map((tick, index) => (
            <g key={tick} aria-hidden>
              <line
                x1={labelWidth}
                x2={right}
                y1={toY(tick)}
                y2={toY(tick)}
                stroke={tick === 0 ? palette.neutralTertiaryAlt : palette.neutralLight}
              />
              <text x={labelWidth - 8} y={toY(tick)} dy="0.32em" textAnchor="end" fill={palette.neutralSecondary}>
                {tickLabels[index]}
              </text>
            </g>
          ))
        ) : (
          <line x1={toX(0)} x2={toX(0)} y1={0} y2={height} stroke={palette.neutralTertiaryAlt} aria-hidden />
        )}

        {type === 'line' && activeMark && (
          <line x1={activeMark.x} x2={activeMark.x} y1={MARGIN.top} y2={MARGIN.top + PLOT_HEIGHT} stroke={palette.neutralTertiary} aria-hidden />
        )}
        {type === 'line' && (
          <polyline
            points={marks.map(({ x, y }) => `${x},${y}`).join(' ')}
            fill="none"
            stroke={palette.themePrimary}
            strokeWidth={2}
            strokeLinejoin="round"
            strokeLinecap="round"
            aria-hidden
          />
        )}

        {marks.map(({ point, x, y, hit, bar }, index) => {
          const noteIndex = notes.findIndex((note) => note.point === point.key);
          const isSelected = point.key === selected;
          const isFaded = selected !== undefined && !isSelected;
          const showValue = !isTime || isSelected || (type === 'line' && point === lastMark.point);
          // The value sits beyond the mark, and a pin beyond the value.
          const valueText = formatValue(point.value);
          const isAtEnd = isTime && type === 'line' && point === lastMark.point;
          const valueX = isTime && !isAtEnd ? x : x + (point.value < 0 && !isTime ? -8 : 8);
          const pin = isTime
            ? { x, y: Math.max(10, y - (showValue && !isAtEnd ? 34 : 20)) }
            : { x: Math.min(width - 10, valueX + valueText.length * 7 + 14), y };
          return (
            <g
              key={point.key}
              className={styles.point}
              role="button"
              tabIndex={0}
              aria-pressed={isSelected}
              aria-label={`${point.label}: ${valueText}${noteIndex >= 0 ? `. Note: ${notes[noteIndex].text}` : ''}`}
              onClick={() => onSelect(point.key)}
              onKeyDown={(event) => {
                if (event.key === 'Enter' || event.key === ' ') {
                  event.preventDefault();
                  onSelect(point.key);
                }
              }}
              onPointerEnter={() => setActive(point.key)}
              onPointerLeave={() => setActive(undefined)}
              onFocus={() => setActive(point.key)}
              onBlur={() => setActive(undefined)}
            >
              <rect className="focus" {...hit} fill="transparent" stroke="transparent" strokeWidth={2} rx={4} />
              {bar ? (
                <path
                  d={bar}
                  fill={isFaded ? palette.neutralTertiaryAlt : point.key === active ? palette.themeDarkAlt : palette.themePrimary}
                />
              ) : (
                <circle
                  cx={x}
                  cy={y}
                  r={isSelected ? 7 : 4}
                  fill={palette.themePrimary}
                  stroke={semanticColors.bodyBackground}
                  strokeWidth={2}
                />
              )}
              {!isTime && (
                <text x={labelWidth - 10} y={y} dy="0.32em" textAnchor="end" fill={palette.neutralPrimary} fontWeight={isSelected ? 600 : 400}>
                  {clip(point.label, labelWidth - 10)}
                </text>
              )}
              {isTime && index % labelEvery === 0 && (
                <text x={x} y={height - 8} textAnchor="middle" fill={palette.neutralSecondary}>
                  {point.label}
                </text>
              )}
              {showValue && (
                <text
                  x={valueX}
                  y={isTime && !isAtEnd ? y - 12 : y}
                  dy={isTime && !isAtEnd ? undefined : '0.32em'}
                  textAnchor={isTime && !isAtEnd ? 'middle' : point.value < 0 && !isTime ? 'end' : 'start'}
                  fill={palette.neutralPrimary}
                  fontWeight={600}
                >
                  {valueText}
                </text>
              )}
              {noteIndex >= 0 && <Pin {...pin} number={noteIndex + 1} />}
            </g>
          );
        })}
      </svg>

      {activeMark && (
        <div
          className={styles.tooltip}
          aria-hidden
          // Beside a point on a line or above a bar, so that it never hides the value or a note.
          style={
            isTime
              ? {
                  left: activeMark.x,
                  top: activeMark.y,
                  transform: `translate(${activeMark.x > width / 2 ? 'calc(-100% - 18px)' : '18px'}, -50%)`
                }
              : {
                  left: Math.min(width - 90, Math.max(90, activeMark.x)),
                  top: activeMark.y - 14,
                  transform: 'translate(-50%, -100%)'
                }
          }
        >
          <span className={styles.tooltipValue}>{formatValue(activeMark.point.value)}</span>
          {activeMark.point.label}, from {formatValue(activeMark.point.rows)} {activeMark.point.rows === 1 ? 'row' : 'rows'}
        </div>
      )}
    </div>
  );
}

function Pin({ x, y, number }: { readonly x: number; readonly y: number; readonly number: number }): React.ReactElement {
  const { palette } = useTheme();
  return (
    <g aria-hidden>
      <circle cx={x} cy={y} r={9} fill={palette.neutralPrimary} />
      <text x={x} y={y} dy="0.35em" textAnchor="middle" fill={palette.white} fontSize={11} fontWeight={600}>
        {number}
      </text>
    </g>
  );
}
