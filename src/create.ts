// Entries in the "New" menu of the Files app that create an empty document
// and open it in the editor.
import { getRequestToken } from '@nextcloud/auth';
import { Permission, addNewFileMenuEntry, getUniqueName, type IFolder, type INode } from '@nextcloud/files';
import { t } from '@nextcloud/l10n';
import { generateUrl } from '@nextcloud/router';

/** Empty documents as base64, keyed by file extension. The build creates
 * them with the engine and injects them here. */
declare const __EMPTY_DOCUMENTS__: Record<string, string>;

const APP = 'browser_office';

const ICONS = {
  odt: 'M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8l-6-6zm-1 7V3.5L18.5 9H13zM8 13h8v1.5H8V13zm0 3h8v1.5H8V16zm0-6h3v1.5H8V10z',
  ods: 'M19 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V5a2 2 0 0 0-2-2zM9 19H5v-4h4v4zm0-6H5V9h4v4zm5 6h-4v-4h4v4zm0-6h-4V9h4v4zm5 6h-4v-4h4v4zm0-6h-4V9h4v4zm0-6H5V5h14v2z',
  odp: 'M19 3H5a2 2 0 0 0-2 2v10a2 2 0 0 0 2 2h6v2H8v2h8v-2h-3v-2h6a2 2 0 0 0 2-2V5a2 2 0 0 0-2-2zm0 12H5V5h14v10z',
};

async function create(extension: keyof typeof ICONS, label: string, folder: IFolder, content: INode[]): Promise<void> {
  const suggestion = getUniqueName(`${label}.${extension}`, content.map((node) => node.basename));
  const entered = window.prompt(t(APP, 'File name'), suggestion)?.trim();
  if (!entered) return;
  if (/[\\/]/.test(entered)) {
    window.alert(t(APP, 'The file name must not contain "/" or "\\".'));
    return;
  }
  const name = entered.toLowerCase().endsWith(`.${extension}`) ? entered : `${entered}.${extension}`;

  const bytes = Uint8Array.from(atob(__EMPTY_DOCUMENTS__[extension]), (char) => char.charCodeAt(0));
  let response: Response;
  try {
    response = await fetch(`${folder.encodedSource}/${encodeURIComponent(name)}`, {
      method: 'PUT',
      headers: {
        requesttoken: getRequestToken() ?? '',
        'X-Requested-With': 'XMLHttpRequest',
        'Content-Type': 'application/octet-stream',
        // Fail if the file exists instead of overwriting it.
        'If-None-Match': '*',
      },
      body: bytes,
      credentials: 'same-origin',
    });
  } catch (error) {
    // The request was not sent or got no response, for example when offline.
    console.error('[browser_office]', error);
    window.alert(t(APP, 'Could not create the file.'));
    return;
  }
  if (response.status === 412) {
    window.alert(t(APP, 'A file with this name already exists.'));
    return;
  }
  // The header value is the zero-padded file id followed by the instance id.
  const fileId = parseInt(response.headers.get('OC-FileId') ?? '', 10);
  if (!response.ok || Number.isNaN(fileId)) {
    window.alert(t(APP, 'Could not create the file (HTTP {status}).', { status: response.status }));
    return;
  }
  // "#edit" makes the editor start in edit mode.
  window.location.assign(generateUrl('/apps/browser_office/edit/{fileId}', { fileId }) + '#edit');
}

const ENTRIES: [keyof typeof ICONS, string][] = [
  ['odt', t(APP, 'New document')],
  ['ods', t(APP, 'New spreadsheet')],
  ['odp', t(APP, 'New presentation')],
];

ENTRIES.forEach(([extension, label], index) => {
  addNewFileMenuEntry({
    id: `browser-office-new-${extension}`,
    displayName: label,
    iconSvgInline: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><path d="${ICONS[extension]}"/></svg>`,
    order: 20 + index,
    enabled: (folder) => (folder.permissions & Permission.CREATE) !== 0,
    handler: (folder, content) => void create(extension, label, folder, content),
  });
});
