import * as React from 'react';
import { setIconOptions } from '@fluentui/react';
import { act, fireEvent, render, screen } from '@testing-library/react';
import { ChartExplorer } from '../src/webparts/chartExplorer/ChartExplorer';
import { Explorer } from '../src/webparts/chartExplorer/explorer';
import { SampleDataProvider } from '../src/webparts/chartExplorer/sampleData';
import { projects } from './fakeProvider';

// SharePoint registers the icons.
setIconOptions({ disableWarnings: true });

describe('ChartExplorer', () => {
  let container: HTMLElement;
  let explorer: Explorer;

  const points = (): Element[] => Array.from(container.querySelectorAll('svg [role="button"]'));
  const clickText = (text: string): Promise<void> =>
    act(async () => {
      fireEvent.click(screen.getByText(text));
    });

  beforeEach(async () => {
    explorer = new Explorer(new SampleDataProvider(projects));
    await act(async () => {
      ({ container } = render(<ChartExplorer explorer={explorer} />));
    });
  });

  it('starts with sales by month and lets the user select a point', () => {
    expect(points()).toHaveLength(12);
    fireEvent.keyDown(points()[3], { key: 'Enter' });
    expect(points()[3].getAttribute('aria-pressed')).toBe('true');
    expect(explorer.getView().selectedByUser).toEqual(explorer.getState().chart?.points[3]);
  });

  it('shows what the agent does, and the same figures as a table', async () => {
    await act(async () => {
      await explorer.show({
        measure: 'sum',
        valueColumn: 'Revenue',
        groupBy: 'Shop',
        filters: [{ column: 'Product', operator: 'equals', value: 'Tea' }]
      });
      explorer.addNote('Station', 'Busiest shop');
    });
    expect(points()).toHaveLength(4);
    expect(container.textContent).toContain('Only where Product is Tea');
    expect(container.querySelector('ol')?.textContent).toBe('Station: Busiest shop');
    await clickText('Show table');
    expect(container.querySelectorAll('tbody tr')).toHaveLength(4);
    await clickText('Clear filters');
    expect(explorer.getView().filters).toBeUndefined();
  });

  it('warns when a list was not read completely', async () => {
    await act(() => explorer.open('list-1'));
    expect(container.textContent).toContain('Number of items by Stage');
    expect(await screen.findByText(/not the full totals/)).toBeTruthy();
  });
});
