import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { getToolRegistry } from 'spfx-webmcp';
import { createFluentConfirmationProvider } from 'spfx-webmcp/fluent';

import { Board } from './board';
import { HelpDesk } from './HelpDesk';
import { SharePointRequestStore } from './requestList';
import { registerHelpDeskTools } from './tools';

export default class HelpDeskWebPart extends BaseClientSideWebPart<{}> {
  private _root: Root | undefined;
  private _board!: Board;
  private _cleanups: (() => void)[] = [];

  protected async onInit(): Promise<void> {
    await super.onInit();
    const { web, user } = this.context.pageContext;
    this._board = new Board(new SharePointRequestStore(this.context.spHttpClient, web.absoluteUrl), user.displayName);

    const registry = getToolRegistry();
    // Lets the write tools ask for confirmation on pages where the extension is not running.
    this._cleanups.push(registry.addConfirmationProvider(createFluentConfirmationProvider()));
    try {
      this._cleanups.push(registerHelpDeskTools(registry, this._board, this.manifest.id, this.domElement));
    } catch (error) {
      // Another solution has one of the names. The board itself still works.
      console.warn((error as Error).message);
    }
  }

  public render(): void {
    this._root = this._root ?? createRoot(this.domElement);
    this._root.render(React.createElement(HelpDesk, { board: this._board }));
  }

  protected onDispose(): void {
    this._cleanups.splice(0).forEach((cleanup) => cleanup());
    this._root?.unmount();
    super.onDispose();
  }
}
