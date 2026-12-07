// Runs inside the sandboxed frame served by lib/Http/FrameResponse.php.
// It shows each rendered document in a nested srcdoc frame, which inherits
// this frame's Content-Security-Policy and sandbox, and passes the editor
// page's MessagePort on to the document.
import { INIT } from './protocol.ts';

let listening = false;
let inner: HTMLIFrameElement | null = null;

/** Removes the WebRTC API from the document. WebRTC can send data to any
 * host, and the frame's Content-Security-Policy cannot restrict it. This is
 * hardening, not a guarantee: a script can obtain the API again from a
 * nested frame. */
const GUARD =
  '<script>for(const n of["RTCPeerConnection","webkitRTCPeerConnection","RTCDataChannel"])' +
  'try{Object.defineProperty(window,n,{value:undefined,writable:false,configurable:false})}catch{}</script>';

function load(html: string, port: MessagePort): void {
  const bridge = document.getElementById('browser-office-bridge')?.textContent ?? '';
  const script = `<script>${bridge}</script>`;
  const end = html.lastIndexOf('</body>');
  let page = end < 0 ? html + script : html.slice(0, end) + script + html.slice(end);
  // The guard must run before any other script, so it goes first in <head>.
  const head = /<head[^>]*>/i.exec(page);
  if (head) {
    const at = head.index + head[0].length;
    page = page.slice(0, at) + GUARD + page.slice(at);
  } else {
    page = page.replace(/^(\s*<!doctype[^>]*>)?/i, (doctype) => doctype + GUARD);
  }

  inner?.remove();
  inner = document.createElement('iframe');
  inner.addEventListener(
    'load',
    () => inner?.contentWindow?.postMessage({ type: INIT }, '*', [port]),
    { once: true },
  );
  inner.srcdoc = page;
  document.body.append(inner);
}

window.addEventListener('message', (event) => {
  // Accept one port only, and only from the embedding page.
  if (listening || event.source !== window.parent) return;
  if (event.data?.type !== INIT || !event.ports[0]) return;
  listening = true;
  const port = event.ports[0];
  port.onmessage = (message) => {
    if (message.data?.type === 'load' && message.ports[0]) {
      load(String(message.data.html), message.ports[0]);
    }
  };
  port.postMessage({ type: 'ready' });
});
