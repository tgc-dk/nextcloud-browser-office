// Loaded by the Files app. Registers the file actions that open a document
// in the editor and the "New" menu entries (see create.ts).
import { DefaultType, FileType, Permission, registerFileAction, type IFileAction } from '@nextcloud/files';
import { t } from '@nextcloud/l10n';
import { generateUrl } from '@nextcloud/router';
import './create.ts';
import { OFFICE_EXTENSIONS, OTHER_EXTENSIONS, extensionOf } from './formats.ts';

const ICON =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8l-6-6zm-1 7V3.5L18.5 9H13zM8 13h8v1.5H8V13zm0 3h8v1.5H8V16zm0-6h3v1.5H8V10z"/></svg>';

function action(id: string, extensions: Set<string>, isDefault: boolean): IFileAction {
  return {
    id,
    displayName: () => t('browser_office', 'Open with Browser Office'),
    iconSvgInline: () => ICON,
    enabled: ({ nodes }) => {
      if (nodes.length !== 1) return false;
      const node = nodes[0];
      return (
        node.type === FileType.File &&
        node.fileid !== undefined &&
        (node.permissions & Permission.READ) !== 0 &&
        extensions.has(extensionOf(node.basename))
      );
    },
    exec: async ({ nodes }) => {
      window.location.assign(
        generateUrl('/apps/browser_office/edit/{fileId}', { fileId: nodes[0].fileid }),
      );
      return null;
    },
    order: isDefault ? -10 : 50,
    ...(isDefault ? { default: DefaultType.DEFAULT } : {}),
  };
}

registerFileAction(action('browser-office-open', OFFICE_EXTENSIONS, true));
registerFileAction(action('browser-office-open-other', OTHER_EXTENSIONS, false));
