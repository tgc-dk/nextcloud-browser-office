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
  'doc', 'xls', 'xlt', 'ppt', 'pps',
  // Apple iWork
  'pages', 'numbers',
  'rtf',
]);

/** Formats for which the action is a menu entry only: Nextcloud already has
 * a viewer for them (pdf, csv, txt, md), or the extension is also used for
 * unrelated files (key: Keynote or private key; dot: Word template or
 * Graphviz). */
export const OTHER_EXTENSIONS = new Set(['pdf', 'csv', 'txt', 'md', 'key', 'dot']);

export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot < 0 ? '' : name.slice(dot + 1).toLowerCase();
}
