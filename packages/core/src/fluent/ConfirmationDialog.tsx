import * as React from 'react';
import {
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  PrimaryButton
} from '@fluentui/react';
import type { ConfirmationRequest } from '../types';

export interface ConfirmationStrings {
  readonly title: string;
  readonly intro: string;
  readonly toolLabel: string;
  readonly allow: string;
  readonly cancel: string;
}

export interface ConfirmationDialogProps {
  readonly request: ConfirmationRequest;
  readonly strings: ConfirmationStrings;
  /** Ignore clicks dispatched by page script, and clicks made before the user could have read the dialog. */
  readonly guardClicks: boolean;
  onDecision(confirmed: boolean): void;
}

// Stops a double-click on one dialog from also approving the next one in the queue.
const MINIMUM_READ_MS = 500;

const detailsStyle: React.CSSProperties = {
  maxHeight: 240,
  overflowY: 'auto',
  margin: '12px 0',
  overflowWrap: 'anywhere',
  whiteSpace: 'pre-wrap'
};

const termStyle: React.CSSProperties = { fontWeight: 600 };
const valueStyle: React.CSSProperties = { margin: '0 0 8px' };

export function ConfirmationDialog(props: ConfirmationDialogProps): React.ReactElement {
  const { request, strings, guardClicks, onDecision } = props;
  const openedAt = React.useRef(performance.now());

  const onAllow = (event: React.MouseEvent<unknown>): void => {
    const isDeliberate = event.nativeEvent.isTrusted && performance.now() - openedAt.current >= MINIMUM_READ_MS;
    if (!guardClicks || isDeliberate) {
      onDecision(true);
    }
  };

  return (
    <Dialog
      hidden={false}
      onDismiss={() => onDecision(false)}
      minWidth={420}
      modalProps={{ isBlocking: true }}
      dialogContentProps={{ type: DialogType.normal, title: strings.title, subText: strings.intro }}
    >
      <p style={termStyle}>{request.summary}</p>
      {request.details.length > 0 && (
        // Focusable so keyboard users can scroll long content.
        <dl style={detailsStyle} tabIndex={0}>
          {request.details.map((detail, index) => (
            <React.Fragment key={index}>
              <dt style={termStyle}>{detail.label}</dt>
              <dd style={valueStyle}>{detail.value}</dd>
            </React.Fragment>
          ))}
        </dl>
      )}
      <p>
        {strings.toolLabel}: {request.toolTitle} ({request.toolName})
      </p>
      <DialogFooter>
        <PrimaryButton onClick={onAllow} text={strings.allow} />
        <DefaultButton autoFocus onClick={() => onDecision(false)} text={strings.cancel} />
      </DialogFooter>
    </Dialog>
  );
}
