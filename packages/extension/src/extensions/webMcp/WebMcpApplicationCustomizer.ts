import { Log } from '@microsoft/sp-core-library';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { getToolRegistry } from 'spfx-webmcp';

import { parseSettings, type WebMcpProperties } from '../../settings';
import { startWebMcp } from '../../startWebMcp';
import { createStandardTools } from '../../tools';

const LOG_SOURCE: string = 'WebMcpApplicationCustomizer';

async function loadPolyfill(): Promise<void> {
  const { installWebMCP } = await import(/* webpackChunkName: 'webmcp-polyfill' */ '@w3c/webmcp-polyfill');
  installWebMCP();
}

/** Offers the standard SharePoint tools to browser agents on every modern page. */
export default class WebMcpApplicationCustomizer extends BaseApplicationCustomizer<WebMcpProperties> {
  private _stop: (() => void) | undefined;

  public onInit(): Promise<void> {
    this._stop = startWebMcp({
      registry: getToolRegistry(),
      owner: this.manifest.id,
      settings: parseSettings(this.properties),
      tools: createStandardTools(this.context),
      loadPolyfill,
      warn: (message) => Log.warn(LOG_SOURCE, message, this.context.serviceScope)
    });
    return Promise.resolve();
  }

  protected onDispose(): void {
    this._stop?.();
    this._stop = undefined;
    super.onDispose();
  }
}
