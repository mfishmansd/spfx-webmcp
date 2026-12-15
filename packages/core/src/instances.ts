import type { ToolHandle } from './types';

/**
 * For components that can be on a page more than once. Whenever the user clicks in the element or moves the focus
 * into it, its tools become the active ones, so that an agent works with the instance the user is looking at.
 * Returns a function that stops this.
 */
export function activateOnInteraction(element: HTMLElement, handles: readonly ToolHandle[]): () => void {
  const activate = (): void => handles.forEach((handle) => handle.activate?.());
  // While capturing, so that a component that stops these events does not prevent it.
  element.addEventListener('pointerdown', activate, true);
  element.addEventListener('focusin', activate, true);
  return () => {
    element.removeEventListener('pointerdown', activate, true);
    element.removeEventListener('focusin', activate, true);
  };
}
