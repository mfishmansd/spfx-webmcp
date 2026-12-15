import * as React from 'react';
import { createRoot } from 'react-dom/client';
import type { ConfirmationProvider, ConfirmationRequest } from '../types';
import { ConfirmationDialog, type ConfirmationStrings } from './ConfirmationDialog';

export type { ConfirmationStrings } from './ConfirmationDialog';

export interface FluentConfirmationOptions {
  readonly strings?: Partial<ConfirmationStrings>;
  /**
   * Ignore "Allow" clicks that are dispatched by page script or come right after the dialog opens.
   * Defaults to `true`; only turn it off in tests.
   */
  readonly guardClicks?: boolean;
}

const DEFAULT_STRINGS: ConfirmationStrings = {
  title: 'Allow this change?',
  intro: 'An AI agent wants to make a change as you.',
  toolLabel: 'Tool',
  allow: 'Allow',
  cancel: 'Cancel'
};

/** Asks the user in a Fluent UI dialog. Needs React 18 and Fluent UI 8, which SPFx 1.24 provides. */
export function createFluentConfirmationProvider(options: FluentConfirmationOptions = {}): ConfirmationProvider {
  const strings = { ...DEFAULT_STRINGS, ...options.strings };
  const guardClicks = options.guardClicks ?? true;
  let queue: Promise<unknown> = Promise.resolve();

  const show = (request: ConfirmationRequest): Promise<boolean> =>
    new Promise((resolve) => {
      if (request.signal.aborted) {
        resolve(false);
        return;
      }

      const container = document.body.appendChild(document.createElement('div'));
      const root = createRoot(container);
      // `finish` and `onAbort` refer to each other, and neither runs before both exist.
      const finish = (confirmed: boolean): void => {
        // eslint-disable-next-line @typescript-eslint/no-use-before-define
        request.signal.removeEventListener('abort', onAbort);
        root.unmount();
        container.remove();
        resolve(confirmed);
      };
      const onAbort = (): void => finish(false);

      request.signal.addEventListener('abort', onAbort);
      root.render(
        React.createElement(ConfirmationDialog, { request, strings, guardClicks, onDecision: finish })
      );
    });

  return {
    // One dialog at a time, so requests never cover each other.
    confirm(request) {
      const result = queue.then(() => show(request));
      queue = result.catch(() => undefined);
      return result;
    }
  };
}
