// Messages between the editor page (Nextcloud origin) and the sandboxed
// frames. Two MessagePorts are used:
// - editor page <-> frame: `ready` and `load`.
// - editor page <-> rendered document: everything else. A new port is
//   transferred with each `load`.

/** Type of the first message to a window. It is sent with
 * `window.postMessage` and transfers the port. */
export const INIT = 'browser-office:init';

/** Calls the editor page may make. Each is a method of the document's `odr`
 * object, except `editing.takeOperations`, which the bridge implements. The
 * bridge rejects any call not listed here. */
export const CALLS = [
  'editing.enable',
  'editing.disable',
  'editing.isEnabled',
  'editing.isEditable',
  'editing.supports',
  'editing.takeOperations',
  'editing.undo',
  'editing.redo',
  'editing.format',
  'editing.toggle',
  'adjustZoom',
  'resetZoom',
  'search',
  'searchNext',
  'searchPrevious',
  'resetSearch',
] as const;
export type Call = (typeof CALLS)[number];

/** `odr.on*` callbacks forwarded to the editor page, named without the `on`
 * prefix. */
export const EVENTS = [
  'EditChange',
  'EditModeChange',
  'EditRefused',
  'SelectionChange',
  'CellsStale',
  'SearchChange',
  'Error',
] as const;

/** Gestures checked with `editing.supports` once the document has loaded. */
export const GESTURES = ['format', 'toggle', 'undo', 'redo'] as const;

export type ToFrame = { type: 'call'; id: number; call: Call; args: unknown[] };

export type FromFrame =
  | { type: 'loaded'; editable: boolean; supports: Record<string, boolean> }
  | { type: 'result'; id: number; value?: unknown; error?: string }
  | { type: 'event'; name: string; detail: unknown }
  /** Ctrl/Cmd+S was pressed inside the document. */
  | { type: 'save' }
  /** A link in the document was clicked. */
  | { type: 'link'; href: string };
