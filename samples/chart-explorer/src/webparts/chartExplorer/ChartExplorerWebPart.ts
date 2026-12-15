import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { getToolRegistry } from 'spfx-webmcp';

import { ChartExplorer } from './ChartExplorer';
import { Explorer } from './explorer';
import { ListDataProvider } from './listData';
import { SampleDataProvider } from './sampleData';
import { registerChartTools } from './tools';

export default class ChartExplorerWebPart extends BaseClientSideWebPart<{}> {
  private _root: Root | undefined;
  private _explorer!: Explorer;
  private _unregister: (() => void) | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    const lists = new ListDataProvider(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this._explorer = new Explorer(new SampleDataProvider(lists));
    try {
      this._unregister = registerChartTools(getToolRegistry(), this._explorer, this.manifest.id, this.domElement);
    } catch (error) {
      // Another solution has one of the names. The chart itself still works.
      console.warn((error as Error).message);
    }
  }

  public render(): void {
    this._root = this._root ?? createRoot(this.domElement);
    this._root.render(React.createElement(ChartExplorer, { explorer: this._explorer }));
  }

  protected onDispose(): void {
    this._unregister?.();
    this._root?.unmount();
    super.onDispose();
  }
}
