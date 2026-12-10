# Browser Office (powered by OpenDocument.core)

A Nextcloud app for viewing and editing office documents in the browser. It
uses [OpenDocument.core](https://github.com/opendocument-app/OpenDocument.core)
compiled to WebAssembly (`@opendocument/odr-core`). No document server is
required: the file is loaded over WebDAV, rendered and edited in the browser,
and saved back over WebDAV.

![A text document open for editing in Browser Office](screenshots/text-document.png)

This app is an independent project. It is not affiliated with or endorsed by
the OpenDocument.core project.

## Supported formats

| Format | View | Edit and save |
|---|---|---|
| odt, ods, odp, odg and the flat XML forms (fodt, fods, fodp, fodg) | yes | yes |
| docx, xlsx, pptx | yes | yes |
| csv, txt | yes | yes |
| doc, xls, ppt, rtf, pages, numbers, key | yes | no |
| pdf, md | yes | no |

Format support is defined by the engine. Supported edits are: inserting and
deleting text, splitting and merging paragraphs, bold, italic, underline,
strikethrough, paragraph alignment, and cell values. The engine rejects any
edit it cannot write back to the file.

Password-protected documents open read-only, because the engine cannot save
with a password.

Before editing starts, a warning explains that unsupported content may not be
preserved. Each user can turn the warning off in the dialog. To show it again
for a user, run `occ user:setting <user> browser_office hide_edit_warning --delete`.

New text documents (odt), spreadsheets (ods) and presentations (odp) can be
created from the "New" menu of the Files app.

## Requirements

- Nextcloud 33 to 35. Tested on 35 only.
- Node.js and npm to build.

## Build and install

```sh
npm ci
npm run build
```

The build writes the scripts and `odr-core.wasm` to `js/`.

Copy the directory to `apps/` or `custom_apps/` in Nextcloud as
`browser_office`, then enable the app:

```sh
occ app:enable browser_office
```

Other scripts:

- `npm run watch` rebuilds on change.
- `npm run typecheck` runs the TypeScript compiler without output.
- `npm run package` builds the app and writes the release archive to
  `build/browser_office.tar.gz`. The archive must be signed before it is
  uploaded to the Nextcloud app store.

## Architecture

```
Files app ──(file action)──> /apps/browser_office/edit/{fileId}    editor page, Nextcloud origin
                               │  WebDAV GET/PUT, odr-core.wasm
                               └─ <iframe src="/apps/browser_office/frame">    sandboxed, opaque origin
                                    └─ <iframe srcdoc="rendered document + bridge">
```

| File | Purpose |
|---|---|
| `src/files.ts` | Registers the file action. It is the default action for office formats and a menu entry for pdf, csv, txt and md. |
| `src/create.ts` | Adds the "New" menu entries. The empty documents are created by the engine at build time and embedded in the script. |
| `src/editor.ts` | The editor page: toolbar, engine, load and save. A save sends `If-Match` with the ETag of the loaded version. If the file has changed on the server, the user is asked before it is overwritten. |
| `lib/Http/FrameResponse.php` | Serves the frame that displays the document. |
| `src/frame.ts` | Runs in the frame. Places the rendered document in a nested frame. |
| `src/bridge.ts` | Runs in the rendered document. Relays calls and events to the editor page over a `MessagePort`. |
| `src/protocol.ts` | Defines the messages and the list of calls the editor page may make. |

### Why a separate frame

Rendered documents contain inline scripts and styles. Nextcloud's nonce-based
Content-Security-Policy blocks these, so the document is shown in a frame with
its own policy:

- `sandbox allow-scripts` gives the frame an opaque origin. A document cannot
  access the Nextcloud session.
- `default-src 'none'` blocks all network access from the document.

The policy cannot restrict WebRTC, so the frame removes the WebRTC API from
each document. This is hardening only: a script running in the document could
obtain the API again from a nested frame.

Links in a document are not followed inside the frame. The editor page opens
them in a new tab after the user confirms the target.

## Translations

User interface strings are passed through `t()` and translated from the files
in `l10n/`. Included languages: Danish (`da`), French (`fr`), German (`de`,
and `de_DE` for the formal form), Spanish (`es`), Swedish (`sv`) and
Portuguese (`pt_PT`, `pt_BR`).

To add a language, copy `l10n/da.json` and `l10n/da.js` to files named after
the language code, for example `nl.json` and `nl.js`, and translate the
values. Both files must contain the same entries; Nextcloud reads the `.js`
file in the browser and the `.json` file on the server. Set the plural rule
of the language in both files.

## Known limitations

- Public share links are not supported. Only files in the user's own file
  tree can be opened.
- The engine runs on the main thread. Rendering a large document blocks the
  tab until it completes.
- No collaborative editing and no file locking. Concurrent changes are
  detected by the ETag check on save.
- Messages produced by the engine, such as the reason an edit was rejected,
  are shown in English.
- No automated tests.

## License

Copyright (C) 2026 Tomas Groth.

This program is free software: you can redistribute it and/or modify it under
the terms of the GNU Affero General Public License as published by the Free
Software Foundation, either version 3 of the License, or (at your option) any
later version. See `LICENSE`.

The release archive contains third-party software:

- `js/odr-core.wasm` is the unmodified WebAssembly build of
  [OpenDocument.core](https://github.com/opendocument-app/OpenDocument.core),
  licensed under MPL-2.0. Its source code is available at that address. The
  version is the one pinned in `package-lock.json`.
- The scripts in `js/` bundle npm packages under their own licences.
- The icons are Material Design icons by Google, licensed under Apache-2.0.

`THIRD-PARTY-NOTICES.md` lists all third-party software and its licences. The
licence texts are in `licenses/`.
