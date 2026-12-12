import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { getToolRegistry, type ToolHandle } from 'spfx-webmcp';

import { getContacts, type Contact } from './contacts';
import { createContactsTool } from './contactsTool';
import { TeamContacts } from './TeamContacts';

export default class TeamContactsWebPart extends BaseClientSideWebPart<{}> {
  private _root: Root | undefined;
  private _tool: ToolHandle | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    try {
      this._tool = getToolRegistry().register(createContactsTool(this._loadContacts), { owner: this.manifest.id });
    } catch (error) {
      // Another solution has the name. The web part itself still works.
      console.warn((error as Error).message);
    }
  }

  public render(): void {
    this._root = this._root ?? createRoot(this.domElement);
    this._root.render(React.createElement(TeamContacts, { loadContacts: this._loadContacts }));
  }

  protected onDispose(): void {
    this._tool?.unregister();
    this._root?.unmount();
    super.onDispose();
  }

  private readonly _loadContacts = (): Promise<Contact[]> =>
    getContacts(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
}
