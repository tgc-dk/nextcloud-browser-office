// File extensions the Files action is offered for. The engine detects the
// format from the file content; these lists only control where the action
// appears.

/** Office formats. The action is the default for these. */
export const OFFICE_EXTENSIONS = new Set([
  // OpenDocument
  'odt', 'ods', 'odp', 'odg', 'ott', 'ots', 'otp', 'otg', 'fodt', 'fods', 'fodp', 'fodg',
  // Office Open XML
  'docx', 'docm', 'dotx', 'dotm', 'xlsx', 'xlsm', 'xltx', 'xltm', 'pptx', 'pptm', 'ppsx', 'potx',
  // Legacy Microsoft binary
  'doc', 'dot', 'xls', 'xlt', 'ppt', 'pps',
  // Apple iWork
  'pages', 'numbers', 'key',
  'rtf',
]);

/** Formats Nextcloud already has a viewer for. The action is a menu entry
 * only. */
export const OTHER_EXTENSIONS = new Set(['pdf', 'csv', 'txt', 'md']);

export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot < 0 ? '' : name.slice(dot + 1).toLowerCase();
}
