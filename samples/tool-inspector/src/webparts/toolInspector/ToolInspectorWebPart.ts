import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { getToolRegistry } from 'spfx-webmcp';
import { createFluentConfirmationProvider } from 'spfx-webmcp/fluent';

import { ToolInspector } from './ToolInspector';

export default class ToolInspectorWebPart extends BaseClientSideWebPart<{}> {
  private _root: Root | undefined;
  private _removeConfirmation: (() => void) | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    // Lets write tools be tried on pages where the extension is not running.
    this._removeConfirmation = getToolRegistry().addConfirmationProvider(createFluentConfirmationProvider());
  }

  public render(): void {
    this._root = this._root ?? createRoot(this.domElement);
    this._root.render(React.createElement(ToolInspector, { registry: getToolRegistry() }));
  }

  protected onDispose(): void {
    this._removeConfirmation?.();
    this._root?.unmount();
    super.onDispose();
  }
}
