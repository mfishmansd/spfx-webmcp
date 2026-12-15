import { createToolRegistry, type ToolRegistry } from 'spfx-webmcp';
import { Explorer } from '../src/webparts/chartExplorer/explorer';
import { SampleDataProvider } from '../src/webparts/chartExplorer/sampleData';
import { registerChartTools } from '../src/webparts/chartExplorer/tools';
import { projects } from './fakeProvider';

describe('chart tools', () => {
  let registry: ToolRegistry;
  let explorer: Explorer;
  let unregister: () => void;

  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const call = (name: string, input: object = {}): Promise<any> => registry.execute(`charts.${name}`, input);

  beforeEach(async () => {
    registry = createToolRegistry();
    explorer = new Explorer(new SampleDataProvider(projects));
    unregister = registerChartTools(registry, explorer, 'test', document.body);
    await explorer.start();
  });

  it('describes the data', async () => {
    const { data } = await call('data.describe', { source: 'projects' });
    expect(data.sources).toEqual(['Sample: coffee shop sales', 'Projects']);
    expect(data.columns.map(({ name }: { name: string }) => name)).toEqual(['Title', 'Stage', 'Budget']);
  });

  it('shows a chart on the page and returns its figures', async () => {
    const { data } = await call('view.show', { source: 'Projects', measure: 'sum', valueColumn: 'Budget', groupBy: 'Stage' });
    expect(data.points).toEqual([
      { key: 'Build', label: 'Build', value: 8, rows: 2 },
      { key: 'Plan', label: 'Plan', value: 5, rows: 1 }
    ]);
    expect(data.warning).toMatch(/not the full totals/);
    expect(explorer.getState().chart).toMatchObject({ title: 'Total Budget by Stage', type: 'bars' });
  });

  it('tells the agent which point the user clicked', async () => {
    const [point] = explorer.getState().chart?.points ?? [];
    expect((await call('view.get')).data.selectedByUser).toBeUndefined();
    explorer.select(point.key);
    expect((await call('view.get')).data.selectedByUser).toEqual(point);
    explorer.select(point.key);
    expect((await call('view.get')).data.selectedByUser).toBeUndefined();
  });

  it('pins notes by label, replaces them, and drops them with the chart', async () => {
    const [first] = explorer.getState().chart?.points ?? [];
    await call('view.addNote', { point: first.label.toUpperCase(), text: 'Low' });
    expect((await call('view.addNote', { point: first.key, text: 'Lowest' })).data.notes).toEqual([{ point: first.key, text: 'Lowest' }]);
    expect((await call('view.addNote', { point: 'Mars', text: 'x' })).error.code).toBe('NOT_FOUND');
    await call('view.show', { measure: 'count', groupBy: 'Shop' });
    expect(explorer.getState().notes).toEqual([]);
  });

  it('keeps the chart when a request is wrong', async () => {
    const before = explorer.getState().chart;
    const result = await call('view.show', { measure: 'count', groupBy: 'Shop', type: 'line' });
    expect(result.error).toMatchObject({ code: 'INVALID_INPUT' });
    expect((await call('view.show', { source: 'Nope', measure: 'count', groupBy: 'Shop' })).error.code).toBe('NOT_FOUND');
    expect(explorer.getState()).toMatchObject({ chart: before, isLoading: false });
  });

  it('shows the latest of two requests', async () => {
    const results = await Promise.all([
      call('view.show', { measure: 'count', groupBy: 'Shop' }),
      call('view.show', { measure: 'count', groupBy: 'Product' })
    ]);
    expect(results.map(({ ok }) => ok)).toEqual([false, true]);
    expect(explorer.getState()).toMatchObject({ chart: { title: 'Number of items by Product' }, isLoading: false });
  });

  it('works with the chart the user last clicked in when there are two', async () => {
    unregister();
    const add = async (): Promise<{ element: HTMLElement; chart: Explorer; remove: () => void }> => {
      const element = document.createElement('div');
      const chart = new Explorer(new SampleDataProvider(projects));
      const remove = registerChartTools(registry, chart, 'test', element);
      await chart.start();
      return { element, chart, remove };
    };
    const first = await add();
    const second = await add();
    await second.chart.show({ measure: 'count', groupBy: 'Shop' });
    const title = async (): Promise<string> => (await call('view.get')).data.title;
    const [firstTitle, secondTitle] = [first, second].map(({ chart }) => chart.getState().chart?.title);
    expect(firstTitle).not.toBe(secondTitle);

    expect(await title()).toBe(secondTitle);
    first.element.dispatchEvent(new Event('pointerdown'));
    expect(await title()).toBe(firstTitle);
    second.element.dispatchEvent(new Event('focusin'));
    expect(await title()).toBe(secondTitle);

    second.remove();
    expect(await title()).toBe(firstTitle);
    second.element.dispatchEvent(new Event('pointerdown'));
    expect(await title()).toBe(firstTitle);
    first.remove();
    expect(registry.list()).toEqual([]);
  });

  it('unregisters, and registers nothing when a name is taken', () => {
    expect(() => registerChartTools(registry, explorer, 'other', document.body)).toThrow();
    expect(registry.list()).toHaveLength(4);
    unregister();
    expect(registry.list()).toHaveLength(0);
  });
});
