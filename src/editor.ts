// The editor page. Loads the file over WebDAV, renders it with the engine,
// shows the result in the sandboxed frame, and saves edits back over WebDAV.
import { getCurrentUser, getRequestToken } from '@nextcloud/auth';
import { loadState } from '@nextcloud/initial-state';
import { t } from '@nextcloud/l10n';
import { generateFilePath, generateRemoteUrl, generateUrl } from '@nextcloud/router';
import { Odr, type Document as OdrDocument } from '@opendocument/odr-core';
import { INIT, type Call, type FromFrame, type ToFrame } from './protocol.ts';

const APP = 'browser_office';

interface FileInfo {
  id: number;
  name: string;
  path: string;
  mime: string;
  size: number;
  writable: boolean;
}

const file = loadState<FileInfo>(APP, 'file');
/** The user chose not to see the warning that is shown before editing. */
let hideEditWarning = loadState<boolean>(APP, 'hideEditWarning', false);

// --- WebDAV -----------------------------------------------------------------

function davUrl(): string {
  const uid = getCurrentUser()?.uid ?? '';
  const path = file.path.split('/').map(encodeURIComponent).join('/');
  return `${generateRemoteUrl('dav')}/files/${encodeURIComponent(uid)}${path}`;
}

function davHeaders(extra: Record<string, string> = {}): Record<string, string> {
  return { requesttoken: getRequestToken() ?? '', 'X-Requested-With': 'XMLHttpRequest', ...extra };
}

/** ETag of the loaded file version. Sent as `If-Match` on save to detect
 * changes made by others. */
let etag: string | null = null;

/** Reads the ETag from a response. `OC-ETag` is preferred because proxies
 * and compression modules leave it unchanged. They may mark `ETag` as weak
 * (`W/`) or append `-gzip`, and the server rejects both forms in `If-Match`. */
function etagOf(response: Response): string | null {
  const exact = response.headers.get('OC-ETag');
  if (exact) return exact;
  const value = response.headers.get('ETag');
  return value ? value.replace(/^W\//, '').replace(/-gzip(?="?$)/, '') : null;
}

/** Asks the server for the current ETag of the file. */
async function fetchEtag(): Promise<string | null> {
  const response = await fetch(davUrl(), {
    method: 'PROPFIND',
    headers: davHeaders({ Depth: '0', 'Content-Type': 'application/xml' }),
    body: '<d:propfind xmlns:d="DAV:"><d:prop><d:getetag/></d:prop></d:propfind>',
    credentials: 'same-origin',
  });
  if (!response.ok) return null;
  const xml = new DOMParser().parseFromString(await response.text(), 'application/xml');
  return xml.getElementsByTagNameNS('DAV:', 'getetag')[0]?.textContent ?? null;
}

async function download(): Promise<Uint8Array> {
  const response = await fetch(davUrl(), { headers: davHeaders(), credentials: 'same-origin' });
  if (!response.ok) {
    throw new Error(t(APP, 'Could not load the file (HTTP {status}).', { status: response.status }));
  }
  etag = etagOf(response);
  return new Uint8Array(await response.arrayBuffer());
}

class Conflict extends Error {}

async function upload(bytes: Uint8Array, overwrite: boolean): Promise<void> {
  const headers = davHeaders({ 'Content-Type': file.mime || 'application/octet-stream' });
  if (etag !== null && !overwrite) headers['If-Match'] = etag;
  const response = await fetch(davUrl(), {
    method: 'PUT',
    headers,
    body: bytes as BufferSource,
    credentials: 'same-origin',
  });
  if (response.status === 412) throw new Conflict();
  if (!response.ok) {
    throw new Error(t(APP, 'Could not save the file (HTTP {status}).', { status: response.status }));
  }
  // Without an ETag the next save would skip the conflict check, so ask for
  // it if the response has none.
  etag = etagOf(response) ?? (await fetchEtag().catch(() => null));
}

// --- Document frame ---------------------------------------------------------

/** Time allowed for the frame to start and for a document to load in it. */
const FRAME_TIMEOUT_MS = 60_000;

/** Rejects if `promise` does not settle within `FRAME_TIMEOUT_MS`. */
function withTimeout<T>(promise: Promise<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(
      () => reject(new Error(t(APP, 'The document view did not respond.'))),
      FRAME_TIMEOUT_MS,
    );
    promise.then(resolve, reject).finally(() => clearTimeout(timer));
  });
}

class DocumentFrame {
  readonly element = document.createElement('iframe');
  /** Port to the frame. Carries `load`. */
  #frame: MessagePort | null = null;
  /** Port to the rendered document. Carries calls, results and events. */
  #page: MessagePort | null = null;
  #calls = new Map<number, { resolve: (value: any) => void; reject: (error: Error) => void }>();
  #nextCall = 1;
  #ready: Promise<void>;
  #loaded: ((info: Extract<FromFrame, { type: 'loaded' }>) => void) | null = null;

  onEvent: (name: string, detail: any) => void = () => {};
  onSave: () => void = () => {};

  constructor() {
    this.element.className = 'browser-office-frame';
    this.element.title = file.name;
    this.#ready = new Promise((resolve) => {
      // Send a port on the first load only. If the frame navigates away,
      // the new page gets no port and the old port stops working.
      this.element.addEventListener(
        'load',
        () => {
          const channel = new MessageChannel();
          this.#frame = channel.port1;
          this.#frame.onmessage = (event) => {
            if (event.data?.type === 'ready') resolve();
          };
          // The frame has an opaque origin, so the target origin must be '*'.
          this.element.contentWindow?.postMessage({ type: INIT }, '*', [channel.port2]);
        },
        { once: true },
      );
    });
    this.element.src = generateUrl('/apps/browser_office/frame');
  }

  #post(message: ToFrame): void {
    this.#page?.postMessage(message);
  }

  #receive(message: FromFrame): void {
    switch (message.type) {
      case 'loaded':
        this.#loaded?.(message);
        this.#loaded = null;
        break;
      case 'result': {
        const pending = this.#calls.get(message.id);
        this.#calls.delete(message.id);
        if (message.error !== undefined) pending?.reject(new Error(message.error));
        else pending?.resolve(message.value);
        break;
      }
      case 'event':
        this.onEvent(message.name, message.detail);
        break;
      case 'save':
        this.onSave();
        break;
      case 'link':
        // Open web, mail and phone links only, and only after the user has
        // seen the target. Other schemes are ignored.
        if (/^(https?:|mailto:|tel:)/i.test(message.href)) {
          const target = message.href.length > 300 ? `${message.href.slice(0, 300)}…` : message.href;
          const question = t(APP, 'This link is part of the document. Open it in a new tab?');
          if (window.confirm(`${question}\n\n${target}`)) {
            window.open(message.href, '_blank', 'noopener,noreferrer');
          }
        }
        break;
    }
  }

  async show(html: string): Promise<Extract<FromFrame, { type: 'loaded' }>> {
    await withTimeout(this.#ready);
    this.#page?.close();
    for (const pending of this.#calls.values()) pending.reject(new Error('document replaced'));
    this.#calls.clear();
    const channel = new MessageChannel();
    this.#page = channel.port1;
    this.#page.onmessage = (event: MessageEvent<FromFrame>) => this.#receive(event.data);
    return withTimeout(
      new Promise((resolve) => {
        this.#loaded = resolve;
        this.#frame?.postMessage({ type: 'load', html }, [channel.port2]);
      }),
    );
  }

  call<T = unknown>(call: Call, ...args: unknown[]): Promise<T> {
    if (this.#page === null) return Promise.reject(new Error(t(APP, 'The document is not loaded yet.')));
    return new Promise((resolve, reject) => {
      const id = this.#nextCall++;
      this.#calls.set(id, { resolve, reject });
      this.#post({ type: 'call', id, call, args });
    });
  }
}

// --- Page -------------------------------------------------------------------

const ICONS: Record<string, string> = {
  back: 'M20 11H7.83l5.59-5.59L12 4l-8 8 8 8 1.41-1.41L7.83 13H20v-2z',
  edit: 'M3 17.25V21h3.75L17.81 9.94l-3.75-3.75L3 17.25zM20.71 7.04a1 1 0 0 0 0-1.41l-2.34-2.34a1 1 0 0 0-1.41 0l-1.83 1.83 3.75 3.75 1.83-1.83z',
  undo: 'M12.5 8c-2.65 0-5.05.99-6.9 2.6L2 7v9h9l-3.62-3.62A7.46 7.46 0 0 1 12.5 10.5c3.54 0 6.55 2.31 7.6 5.5l2.37-.78C21.08 11.03 17.15 8 12.5 8z',
  redo: 'M18.4 10.6A10.46 10.46 0 0 0 11.5 8c-4.65 0-8.58 3.03-9.96 7.22L3.9 16a8 8 0 0 1 7.6-5.5c1.95 0 3.73.72 5.12 1.88L13 16h9V7l-3.6 3.6z',
  bold: 'M15.6 10.79A3.74 3.74 0 0 0 13.5 4H7v14h7.04a3.74 3.74 0 0 0 1.56-7.21zM10 6.5h3a1.5 1.5 0 0 1 0 3h-3v-3zm3.5 9H10v-3h3.5a1.5 1.5 0 0 1 0 3z',
  italic: 'M10 4v3h2.21l-3.42 8H6v3h8v-3h-2.21l3.42-8H18V4z',
  underline: 'M12 17a6 6 0 0 0 6-6V3h-2.5v8a3.5 3.5 0 0 1-7 0V3H6v8a6 6 0 0 0 6 6zm-7 2v2h14v-2H5z',
  strikethrough: 'M10 19h4v-3h-4v3zM5 4v3h5v3h4V7h5V4H5zM3 14h18v-2H3v2z',
  left: 'M15 15H3v2h12v-2zm0-8H3v2h12V7zM3 13h18v-2H3v2zm0 8h18v-2H3v2zM3 3v2h18V3H3z',
  center: 'M7 15v2h10v-2H7zm-4 6h18v-2H3v2zm0-8h18v-2H3v2zm4-6v2h10V7H7zM3 3v2h18V3H3z',
  right: 'M3 21h18v-2H3v2zm6-4h12v-2H9v2zm-6-4h18v-2H3v2zm6-4h12V7H9v2zM3 3v2h18V3H3z',
  zoomOut: 'M19 13H5v-2h14v2z',
  zoomIn: 'M19 13h-6v6h-2v-6H5v-2h6V5h2v6h6v2z',
  save: 'M17 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V7l-4-4zm-5 16a3 3 0 1 1 0-6 3 3 0 0 1 0 6zm3-10H5V5h10v4z',
};

function button(icon: string, label: string, onClick: () => void, text = ''): HTMLButtonElement {
  const element = document.createElement('button');
  element.type = 'button';
  element.className = 'browser-office-button';
  element.title = label;
  element.setAttribute('aria-label', label);
  element.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${ICONS[icon]}"/></svg>`;
  if (text) {
    const span = document.createElement('span');
    span.textContent = text;
    element.append(span);
  }
  element.addEventListener('click', onClick);
  // Keep focus, and with it the selection, in the document.
  element.addEventListener('mousedown', (event) => event.preventDefault());
  return element;
}

/**
 * Shows the warning about the editor's limitations. Resolves to true if the
 * user chooses to edit. Stores the "do not show again" choice only then.
 */
function confirmEditing(): Promise<boolean> {
  const dialog = document.createElement('dialog');
  dialog.className = 'browser-office-dialog';

  const heading = document.createElement('h2');
  heading.textContent = t(APP, 'Editing has limitations');
  const text = document.createElement('p');
  text.textContent = t(
    APP,
    'This editor supports only a part of what office documents can contain. Content it does not support, such as tracked changes, comments or macros, may not be preserved when you save.',
  );
  const advice = document.createElement('p');
  advice.textContent = t(APP, 'Keep a copy of important documents before you edit them here.');

  const label = document.createElement('label');
  label.className = 'browser-office-dialog-option';
  const checkbox = document.createElement('input');
  checkbox.type = 'checkbox';
  label.append(checkbox, t(APP, 'Do not show this warning again'));

  const cancel = document.createElement('button');
  cancel.type = 'button';
  cancel.textContent = t(APP, 'Cancel');
  const confirm = document.createElement('button');
  confirm.type = 'button';
  confirm.className = 'primary';
  confirm.textContent = t(APP, 'Edit');
  const buttons = document.createElement('div');
  buttons.className = 'browser-office-dialog-buttons';
  buttons.append(cancel, confirm);

  dialog.append(heading, text, advice, label, buttons);
  document.body.append(dialog);

  return new Promise((resolve) => {
    cancel.addEventListener('click', () => dialog.close());
    confirm.addEventListener('click', () => dialog.close('edit'));
    // Escape cancels. It is handled here because the browser's own handling
    // of Escape on a modal dialog does not always fire.
    dialog.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        dialog.close();
      }
    });
    dialog.addEventListener('close', () => {
      const accepted = dialog.returnValue === 'edit';
      if (accepted && checkbox.checked) {
        hideEditWarning = true;
        // If the request fails, the warning is shown again in the next
        // session. That is harmless, so the error is only logged.
        fetch(generateUrl('/apps/browser_office/settings/hide-edit-warning'), {
          method: 'POST',
          headers: davHeaders(),
          credentials: 'same-origin',
        }).catch((error) => console.error('[browser_office]', error));
      }
      dialog.remove();
      resolve(accepted);
    });
    dialog.showModal();
    confirm.focus();
  });
}

function group(...children: HTMLElement[]): HTMLDivElement {
  const element = document.createElement('div');
  element.className = 'browser-office-group';
  element.append(...children);
  return element;
}

async function main(): Promise<void> {
  const root = document.getElementById('browser-office-editor');
  if (!root) return;

  const toolbar = document.createElement('div');
  toolbar.className = 'browser-office-toolbar';
  toolbar.setAttribute('role', 'toolbar');
  const status = document.createElement('span');
  status.className = 'browser-office-status';
  status.setAttribute('role', 'status');
  const title = document.createElement('span');
  title.className = 'browser-office-title';
  title.textContent = file.name;

  const frame = new DocumentFrame();
  const stage = document.createElement('div');
  stage.className = 'browser-office-stage';
  stage.append(frame.element);

  let doc: OdrDocument | null = null;
  let editing = false;
  /** The document has edits that are not yet applied to the engine. */
  let pageDirty = false;
  /** The engine has edits that are not yet saved to the server. */
  let unsaved = false;
  let saving = false;
  /** A save was requested while another one was running. */
  let saveAgain = false;
  /** The document may be edited and saved. Set once it has loaded. */
  let canEdit = false;

  const say = (message: string, error = false) => {
    status.textContent = message;
    status.classList.toggle('browser-office-status--error', error);
  };

  /** Makes a call to the document and reports a failure in the status. */
  const run = (call: Call, ...args: unknown[]): void => {
    frame.call(call, ...args).catch((error: Error) => say(error.message, true));
  };

  const dirname = file.path.slice(0, file.path.lastIndexOf('/')) || '/';
  const back = button('back', t(APP, 'Back to files'), () => {
    window.location.assign(generateUrl('/apps/files/files/{id}?dir={dir}', { id: file.id, dir: dirname }));
  });

  const edit = button('edit', t(APP, 'Edit'), () => void toggleEditing(), t(APP, 'Edit'));
  const undo = button('undo', t(APP, 'Undo'), () => run('editing.undo'));
  const redo = button('redo', t(APP, 'Redo'), () => run('editing.redo'));
  const marks = (['bold', 'italic', 'underline', 'strikethrough'] as const).map((mark) => {
    const labels = {
      bold: t(APP, 'Bold'),
      italic: t(APP, 'Italic'),
      underline: t(APP, 'Underline'),
      strikethrough: t(APP, 'Strikethrough'),
    };
    const element = button(mark, labels[mark], () => run('editing.toggle', mark));
    element.dataset.mark = mark;
    return element;
  });
  const aligns = (['left', 'center', 'right'] as const).map((align) => {
    const labels = {
      left: t(APP, 'Align left'),
      center: t(APP, 'Center'),
      right: t(APP, 'Align right'),
    };
    const element = button(align, labels[align], () => run('editing.format', { align }));
    element.dataset.align = align;
    return element;
  });
  const save = button('save', t(APP, 'Save'), () => void saveDocument(), t(APP, 'Save'));
  save.classList.add('browser-office-button--primary');
  const zoomOut = button('zoomOut', t(APP, 'Zoom out'), () => run('adjustZoom', 1 / 1.2));
  const zoomIn = button('zoomIn', t(APP, 'Zoom in'), () => run('adjustZoom', 1.2));

  const history = group(undo, redo);
  const formatting = group(...marks);
  const alignment = group(...aligns);
  const editTools = [history, formatting, alignment];
  edit.hidden = true;
  save.hidden = true;
  for (const tool of editTools) tool.hidden = true;

  toolbar.append(back, title, edit, ...editTools, save, status, group(zoomOut, zoomIn));
  root.append(toolbar, stage);

  const refresh = () => {
    // Save stays visible outside edit mode while there is something to save.
    save.hidden = !canEdit || !(editing || pageDirty || unsaved);
    save.disabled = saving || !(pageDirty || unsaved);
    edit.classList.toggle('browser-office-button--active', editing);
    edit.setAttribute('aria-pressed', String(editing));
  };

  frame.onEvent = (name, detail) => {
    // The document is untrusted. It must not be able to mark a read-only
    // document as changed or put it into edit mode.
    if (!canEdit && (name === 'EditChange' || name === 'EditModeChange')) return;
    switch (name) {
      case 'EditChange':
        pageDirty = detail?.dirty === true;
        undo.disabled = detail?.canUndo === false;
        redo.disabled = detail?.canRedo === false;
        if (pageDirty) say(t(APP, 'Unsaved changes'));
        refresh();
        break;
      case 'EditModeChange':
        editing = detail?.editing === true;
        for (const tool of editTools) tool.hidden = !editing || tool.dataset.unsupported === 'true';
        if (detail?.reason) say(String(detail.message || detail.reason), true);
        refresh();
        break;
      case 'EditRefused':
        say(String(detail?.message || detail?.reason || t(APP, 'This edit is not supported.')), true);
        break;
      case 'SelectionChange':
        for (const mark of marks) {
          mark.classList.toggle('browser-office-button--active', detail?.[mark.dataset.mark!] === true);
        }
        for (const align of aligns) {
          align.classList.toggle('browser-office-button--active', detail?.align === align.dataset.align);
        }
        break;
      case 'Error':
        console.error('[browser_office]', detail);
        break;
    }
  };
  frame.onSave = () => void saveDocument();

  async function toggleEditing(): Promise<void> {
    if (editing) {
      run('editing.disable');
    } else if (hideEditWarning || (await confirmEditing())) {
      run('editing.enable');
    }
  }

  /** Applies the edits recorded in the document to the engine. */
  async function collect(): Promise<void> {
    if (!doc || !pageDirty) return;
    const operations = await frame.call<string>('editing.takeOperations');
    // The document's log is empty now. An edit made from here on arrives as
    // a later EditChange event and sets the flag again.
    pageDirty = false;
    if (JSON.parse(operations).ops.length === 0) return;
    try {
      doc.edit(operations);
    } catch (error) {
      console.error('[browser_office]', error);
      throw new Error(t(APP, 'The changes could not be applied to the document.'));
    }
    unsaved = true;
  }

  async function saveDocument(overwrite = false): Promise<void> {
    // `canEdit` is checked here as well as in the toolbar, because a save
    // can also be requested by the untrusted document.
    if (!doc || !canEdit) return;
    if (saving) {
      saveAgain = true;
      return;
    }
    if (!(pageDirty || unsaved)) return;
    saving = true;
    refresh();
    say(t(APP, 'Saving…'));
    let conflict = false;
    try {
      await collect();
      if (unsaved) {
        await upload(doc.save(), overwrite);
        unsaved = false;
      }
      say(pageDirty ? t(APP, 'Unsaved changes') : t(APP, 'Saved'));
    } catch (error) {
      if (error instanceof Conflict) {
        conflict = true;
      } else {
        console.error('[browser_office]', error);
        say((error as Error).message || t(APP, 'Could not save the file.'), true);
      }
    } finally {
      saving = false;
      refresh();
    }

    if (conflict) {
      saveAgain = false;
      say(t(APP, 'The file was changed by someone else.'), true);
      const replace = window.confirm(
        t(APP, 'The file was changed on the server since you opened it. Overwrite it with your version?'),
      );
      if (replace) await saveDocument(true);
    } else if (saveAgain) {
      // Run the save that was requested while this one was in progress.
      saveAgain = false;
      await saveDocument();
    }
  }

  window.addEventListener('keydown', (event) => {
    if ((event.ctrlKey || event.metaKey) && !event.altKey && event.key.toLowerCase() === 's') {
      event.preventDefault();
      void saveDocument();
    }
  });
  window.addEventListener('beforeunload', (event) => {
    if (pageDirty || unsaved) event.preventDefault();
  });

  // --- Load -----------------------------------------------------------------

  try {
    say(t(APP, 'Loading…'));
    const [bytes, odr] = await Promise.all([
      download(),
      Odr.load({
        locateFile: (name: string) => generateFilePath(APP, 'js', name),
      }),
    ]);

    const dark = getComputedStyle(document.body).getPropertyValue('--background-invert-if-dark').includes('invert(100%)');
    doc = odr.open(bytes, {
      name: file.name,
      editable: file.writable,
      // Render text documents as pages with margins and borders.
      textDocumentMargin: true,
      textDocumentPagination: true,
      textDocumentPageBorders: true,
      colorScheme: dark ? odr.enums.HtmlColorScheme.dark : odr.enums.HtmlColorScheme.light,
    });

    // The engine cannot save with a password. Saving would remove the
    // protection, so encrypted documents are opened read-only.
    let encrypted = false;
    while (doc.isPasswordEncrypted()) {
      encrypted = true;
      const password = window.prompt(t(APP, 'This document is protected. Enter its password:'));
      if (password === null) {
        say(t(APP, 'The document is password protected.'), true);
        return;
      }
      try {
        doc.decrypt(password);
        break;
      } catch (error) {
        if ((error as Error).name !== 'WrongPassword') throw error;
      }
    }

    say(t(APP, 'Rendering…'));
    // Rendering blocks the main thread. Let the status text paint first.
    await new Promise((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));
    const { html } = doc.render(0);
    const loaded = await frame.show(html);

    canEdit = file.writable && !encrypted && loaded.editable && doc.isEditable() && doc.isSavable();
    edit.hidden = !canEdit;
    history.dataset.unsupported = String(!(loaded.supports.undo || loaded.supports.redo));
    formatting.dataset.unsupported = String(!loaded.supports.toggle);
    alignment.dataset.unsupported = String(!loaded.supports.format);
    undo.disabled = true;
    redo.disabled = true;
    refresh();

    // A document created from the "New" menu opens in edit mode. It is
    // empty, so the warning about unsupported content does not apply.
    if (canEdit && window.location.hash === '#edit') await frame.call('editing.enable');

    if (canEdit) say('');
    else if (!file.writable) say(t(APP, 'Read-only: you may not change this file.'));
    else if (encrypted) say(t(APP, 'Read-only: password protected documents cannot be saved.'));
    else say(t(APP, 'Read-only: this format can be viewed but not edited.'));
  } catch (error) {
    console.error('[browser_office]', error);
    const name = (error as Error).name;
    say(
      name === 'UnsupportedFileType' || name === 'UnknownFileType'
        ? t(APP, 'This file type is not supported.')
        : (error as Error).message || t(APP, 'Could not open the document.'),
      true,
    );
  }
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', () => void main());
} else {
  void main();
}
