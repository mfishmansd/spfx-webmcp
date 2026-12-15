import { activateOnInteraction, type ToolDefinition, type ToolHandle, type ToolRegistry } from 'spfx-webmcp';
import type { ChartRequest, Explorer } from './explorer';
import { INTERVALS, MEASURES, OPERATORS } from './query';

// These tools change what is on screen, never any data, so all of them are "read" and none asks for confirmation.

function dataTool(explorer: Explorer): ToolDefinition<{ readonly source?: string }> {
  return {
    name: 'charts.data.describe',
    title: 'Describe chart data',
    description:
      'Returns the data that can be charted on this page and the columns of one source. Use it before charts.view.show.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: { source: { type: 'string', minLength: 1, description: 'Title or id. Default: the source on screen.' } },
      additionalProperties: false
    },
    async execute({ source: wanted }) {
      const sources = await explorer.loadSources();
      const source = await explorer.findSource(wanted);
      return { sources: sources.map(({ title }) => title), source: source.title, columns: await explorer.getColumns(source) };
    }
  };
}

function showTool(explorer: Explorer): ToolDefinition<ChartRequest> {
  return {
    name: 'charts.view.show',
    title: 'Show chart',
    description:
      'Replaces the chart the user is looking at and returns its figures. Changes no data. To find out why a point stands out, filter on it and group by another column.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        source: { type: 'string', minLength: 1, description: 'Title or id. Default: the source on screen.' },
        measure: { type: 'string', enum: MEASURES, description: 'count counts rows.' },
        valueColumn: { type: 'string', minLength: 1, description: 'Number column. Needed for sum and average.' },
        groupBy: { type: 'string', minLength: 1, description: 'Column that makes the bars or points.' },
        interval: { type: 'string', enum: INTERVALS, description: 'For date columns. Default month.' },
        filters: {
          type: 'array',
          maxItems: 5,
          description: 'All must match.',
          items: {
            type: 'object',
            properties: {
              column: { type: 'string', minLength: 1 },
              operator: { type: 'string', enum: OPERATORS },
              value: { type: ['string', 'number'], description: 'For dates: 2026, 2026-03 or 2026-03-31.' }
            },
            required: ['column', 'operator', 'value'],
            additionalProperties: false
          }
        },
        limit: { type: 'integer', minimum: 2, maximum: 20, description: 'Most bars before "Other". Default 12. Not for dates.' },
        type: { type: 'string', enum: ['bars', 'line'], description: 'Default: line for dates, otherwise bars.' },
        title: { type: 'string', maxLength: 100, description: 'Say what the chart shows.' }
      },
      required: ['measure', 'groupBy'],
      additionalProperties: false
    },
    execute: (request) => explorer.show(request)
  };
}

function getTool(explorer: Explorer): ToolDefinition<Record<string, never>> {
  return {
    name: 'charts.view.get',
    title: 'Read chart on screen',
    description:
      'Returns the chart the user is looking at: its figures, filters, notes and the point the user clicked. With several charts on the page, this is the one they last used. Use it when the user says "this", "here" or "that one".',
    access: 'read',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    execute: () => explorer.getView()
  };
}

function noteTool(explorer: Explorer): ToolDefinition<{ readonly point: string; readonly text: string }> {
  return {
    name: 'charts.view.addNote',
    title: 'Pin note to chart',
    description:
      'Pins a short note to a bar or point, to show the user what you mean. Notes disappear when another chart is shown.',
    access: 'read',
    inputSchema: {
      type: 'object',
      properties: {
        point: { type: 'string', minLength: 1, description: 'Label or key of the point.' },
        text: { type: 'string', minLength: 1, maxLength: 160, pattern: '\\S' }
      },
      required: ['point', 'text'],
      additionalProperties: false
    },
    execute: ({ point, text }) => ({ notes: explorer.addNote(point, text).notes })
  };
}

/**
 * Registers all tools, or none if one of the names is taken. With several of these web parts on a page, the tools
 * work with the one whose element the user last clicked in or moved the focus to.
 */
export function registerChartTools(
  registry: ToolRegistry,
  explorer: Explorer,
  owner: string,
  element: HTMLElement
): () => void {
  const handles: ToolHandle[] = [];
  const unregister = (): void => handles.forEach((handle) => handle.unregister());
  try {
    handles.push(registry.register(dataTool(explorer), { owner }));
    handles.push(registry.register(showTool(explorer), { owner }));
    handles.push(registry.register(getTool(explorer), { owner }));
    handles.push(registry.register(noteTool(explorer), { owner }));
  } catch (error) {
    unregister();
    throw error;
  }
  const stopActivating = activateOnInteraction(element, handles);
  return () => {
    stopActivating();
    unregister();
  };
}
