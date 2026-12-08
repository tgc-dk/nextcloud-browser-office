// Runs inside each rendered document. src/frame.ts appends it after the
// renderer's own scripts. It relays calls and events between the document's
// `odr` object and the editor page over a MessagePort.
//
// It must run in the document itself: every sandboxed frame has its own
// opaque origin, so the parent frame cannot access `window.odr`.
import { CALLS, EVENTS, GESTURES, INIT, type FromFrame, type ToFrame } from './protocol.ts';

const odr = (window as any).odr as Record<string, any> | undefined;
let port: MessagePort | null = null;

function send(message: FromFrame): void {
  port?.postMessage(message);
}

/** Reduces a value to JSON data, because `postMessage` throws on functions
 * and DOM nodes. Returns null if the value cannot be serialized. */
function plain(value: unknown): unknown {
  try {
    return value === undefined ? null : JSON.parse(JSON.stringify(value));
  } catch {
    return null;
  }
}

function call(id: number, name: string, args: unknown[]): void {
  if (!(CALLS as readonly string[]).includes(name)) {
    send({ type: 'result', id, error: `not allowed: ${name}` });
    return;
  }
  try {
    if (name === 'editing.takeOperations') {
      // Read and reset the operation log in one step. If these were two
      // calls, an edit made between them would be reset without being read.
      const operations = odr?.editing.getOperations();
      odr?.editing.committed();
      send({ type: 'result', id, value: plain(operations) });
      return;
    }
    let target: any = odr;
    const path = name.split('.');
    const method = path.pop() as string;
    for (const part of path) target = target?.[part];
    if (typeof target?.[method] !== 'function') {
      send({ type: 'result', id, error: `not on this page: ${name}` });
      return;
    }
    send({ type: 'result', id, value: plain(target[method](...args)) });
  } catch (error) {
    send({ type: 'result', id, error: String((error as Error)?.message ?? error) });
  }
}

if (odr) {
  for (const name of EVENTS) {
    odr[`on${name}`] = (detail: unknown, more?: unknown) => {
      send({ type: 'event', name, detail: plain(more === undefined ? detail : [detail, more]) });
    };
  }
}

window.addEventListener(
  'keydown',
  (event) => {
    if ((event.ctrlKey || event.metaKey) && !event.altKey && event.key.toLowerCase() === 's') {
      event.preventDefault();
      send({ type: 'save' });
    }
  },
  true,
);

// Following a link would replace the document inside the frame. Links are
// forwarded to the editor page, which opens them in a new tab. They are
// ignored while editing.
window.addEventListener(
  'click',
  (event) => {
    const anchor = (event.target as Element | null)?.closest?.('a[href]');
    if (!anchor) return;
    const href = anchor.getAttribute('href') ?? '';
    if (href.startsWith('#')) return;
    event.preventDefault();
    if (odr?.editing?.isEnabled?.()) return;
    send({ type: 'link', href });
  },
  true,
);

window.addEventListener('message', (event) => {
  // Accept one port only, and only from the parent frame.
  if (port !== null || event.source !== window.parent) return;
  if (event.data?.type !== INIT || !event.ports[0]) return;
  port = event.ports[0];
  port.onmessage = (message: MessageEvent<ToFrame>) => {
    const data = message.data;
    if (data.type === 'call') call(data.id, data.call, data.args);
  };
  const supports: Record<string, boolean> = {};
  for (const gesture of GESTURES) {
    supports[gesture] = odr?.editing?.supports?.(gesture) === true;
  }
  send({ type: 'loaded', editable: odr?.editing?.isEditable?.() === true, supports });
});
