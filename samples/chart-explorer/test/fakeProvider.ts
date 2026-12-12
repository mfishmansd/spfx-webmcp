import type { DataProvider } from '../src/webparts/chartExplorer/data';

export const projects: DataProvider = {
  getSources: async () => [{ id: 'list-1', title: 'Projects' }],
  getColumns: async () => [
    { name: 'Title', title: 'Title', type: 'text' },
    { name: 'Stage', title: 'Stage', type: 'text' },
    { name: 'Budget', title: 'Budget', type: 'number' }
  ],
  getRows: async () => ({
    rows: [
      { Title: 'A', Stage: 'Plan', Budget: 5 },
      { Title: 'B', Stage: 'Build', Budget: 7 },
      { Title: 'C', Stage: 'Build', Budget: 1 }
    ],
    isComplete: false
  })
};
