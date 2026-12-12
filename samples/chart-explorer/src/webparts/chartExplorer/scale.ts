const compact = new Intl.NumberFormat('en-US', { notation: 'compact', maximumFractionDigits: 1 });
const full = new Intl.NumberFormat('en-US', { maximumFractionDigits: 2 });

export const formatValue = (value: number): string => full.format(value);

/** One style for the whole axis: compact once it reaches 10,000. */
export function formatTicks(ticks: readonly number[]): string[] {
  const isLarge = ticks.some((tick) => Math.abs(tick) >= 10000);
  return ticks.map((tick) => (isLarge ? compact : full).format(tick));
}

/** Round axis values that cover all values and zero. */
export function getTicks(values: readonly number[], count = 4): number[] {
  const low = Math.min(0, ...values);
  const high = Math.max(0, ...values);
  if (low === high) {
    return [0, 1];
  }
  const rough = (high - low) / count;
  const magnitude = 10 ** Math.floor(Math.log10(rough));
  const step = ([1, 2, 5].find((factor) => factor * magnitude >= rough) ?? 10) * magnitude;
  const ticks: number[] = [];
  for (let index = Math.floor(low / step); index <= Math.ceil(high / step); index++) {
    // Removes floating point noise such as 0.30000000000000004.
    ticks.push(Number((index * step).toPrecision(12)));
  }
  return ticks;
}
