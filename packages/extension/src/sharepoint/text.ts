const BLOCK_ELEMENTS = 'p,div,li,h1,h2,h3,h4,h5,h6,tr,br,blockquote,pre';

/** Converts HTML to plain text without running or loading anything in it. */
export function htmlToText(html: string): string {
  const { body } = new DOMParser().parseFromString(html, 'text/html');
  body.querySelectorAll('script,style').forEach((element) => element.remove());
  body.querySelectorAll(BLOCK_ELEMENTS).forEach((element) => element.after('\n'));
  return normalizeWhitespace(body.textContent ?? '');
}

export function normalizeWhitespace(text: string): string {
  return text
    .replace(/[​﻿]/g, '')
    .replace(/[^\S\n]+/g, ' ')
    .replace(/ ?\n ?/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function clip(text: string, maxLength: number): string {
  return text.length > maxLength ? `${text.slice(0, maxLength - 1)}…` : text;
}

interface CanvasControl {
  readonly innerHTML?: string;
  readonly webPartData?: {
    readonly title?: string;
    readonly serverProcessedContent?: { readonly searchablePlainTexts?: Readonly<Record<string, string>> };
  };
}

/** Extracts the readable text from a modern page's `CanvasContent1` JSON. */
export function canvasToText(canvasContent: string | undefined): string {
  if (!canvasContent) {
    return '';
  }
  const controls = JSON.parse(canvasContent) as CanvasControl[];
  return controls
    .map((control) => {
      if (control.innerHTML) {
        return htmlToText(control.innerHTML);
      }
      const texts = control.webPartData?.serverProcessedContent?.searchablePlainTexts;
      return texts ? Object.values(texts).map(htmlToText).filter(Boolean).join('\n') : '';
    })
    .filter(Boolean)
    .join('\n\n');
}
