# Hetu Office editor

The Word, Excel and PowerPoint editor (and PDF viewer) of the Hetu app, **based on ONLYOFFICE**.

Hetu Office uses the editors of [ONLYOFFICE](https://www.onlyoffice.com) by Ascensio System SIA (ONLYOFFICE Docs:
[web-apps](https://github.com/ONLYOFFICE/web-apps) and [sdkjs](https://github.com/ONLYOFFICE/sdkjs), version 9.3.0
build 140), licensed under the GNU Affero General Public License version 3 ([LICENSE.txt](LICENSE.txt)), changed by
TRANSMONY Ltd. **This is not the original ONLYOFFICE software.** ONLYOFFICE is a trademark of Ascensio System SIA.
The ONLYOFFICE logo and all of ONLYOFFICE's copyright and licence notices are kept unchanged.

This repository is the complete source of the editor that the Hetu app serves: it holds our changes, the exact
upstream versions (UPSTREAM.env) and the build that fetches them, applies the changes and builds the files we serve.

## How it works

There is no document server. The Hetu app unlocks a file on the device, opens this editor in a sandboxed frame from
its own address, and hands the file over in memory (`postMessage`). The editor converts it in the browser, the person
edits it, and on Save the editor converts it back and hands the file to the app, which locks it again. The file never
leaves the browser.

* `bridge/index.html`, `bridge/hetu/bridge.js`: the page the app opens. It
  * talks to the app (messages `{ hetuOffice: 1, type, ... }`: editor to app `ready`, `opened`, `dirty`, `saved`,
    `error`, `requestSave`, `exported`, `exportFailed`; app to editor `open`, `save`, `clean`, `close`,
    `export`), only with the app addresses in `bridge/hetu/origins.js`; the full list with every field is at the top of
    `bridge/hetu/bridge.js`;
  * converts `.docx` `.xlsx` `.pptx` with x2t (ONLYOFFICE core compiled to WebAssembly) to the editor's own format and
    back, and (since 19 Dec 2026) makes the copies of File > Download as (the file's own type, PDF, CSV for
    spreadsheets) and Print (a PDF) in the browser too, and hands them to the app (`exported`), which saves, sends or
    prints them;
  * catches Ctrl+S / Cmd+S in the editor and asks the app to save (`requestSave`); the other Office keys are the
    editor's own ([docs/SHORTCUTS.md](docs/SHORTCUTS.md));
  * stands in for the ONLYOFFICE document server for one person (licence, open, locks, save acknowledgements), in the
    page, keeping nothing;
  * (30 Dec 2026) lets several people write in one file: `bridge/hetu/together.js` holds the document server's rules (who
    holds what, whose turn it is) and runs in every browser over one numbered order of messages. The app locks each message;
    its server only numbers it and never sees a document.
* `patches/sdkjs/`: **our only changes to ONLYOFFICE's code**, three small hooks that do nothing unless the page holding
  the editor offers the bridge:
  * `0001-hetu-local-socket.patch`: in `common/editorscommon.js`, `getSocketIO()` returns the bridge's stand-in
    (`window.parent.HetuOfficeSocketIO`);
  * `0002-hetu-local-download-print.patch` (19 Dec 2026): in `common/apiBase.js`, `_downloadAsUsingServer()` hands
    "Download as" and "Print" (with the print panel's page range) to the bridge (`window.parent.HetuOfficeDownloadAs`)
    instead of a document server.
  * `0003-hetu-local-images.patch` (19 Dec 2026): in `common/editorscommon.js`, `UploadImageFiles()` (Insert > Image >
    From file, drag and drop of a picture, a picture fill of a shape) hands the pictures to the bridge
    (`window.parent.HetuOfficeUploadImages`), which keeps them in the page as it keeps pasted pictures, instead of
    uploading them to a document server; `UploadImageUrls()` (used only by the desktop app) answers as a failed
    upload. Inside Hetu no picture is ever sent anywhere; the build fails if a built editor file has the upload
    address without this guard.
  * `0004-hetu-undo-together.patch` (1 Jan 2027): in `cell/api.js`, `_onSaveCallbackInner()`. Several people in one spreadsheet:
    what a person typed between Ctrl+Z and the next round of saving never reached the others, or the undo went out before it
    and the screens ended different. Now that work is sent first and the undo is dropped; an undo that has to wait for the
    answer to a lock is done in the next round. One person alone: nothing changes.
* `patches/web-apps/` (19 Dec 2026): `0001-hetu-download-formats.patch`: in each editor's
  `main/app/view/FileMenuPanels.js` (Word, Excel, PowerPoint, PDF), File > Download as / Save copy as offer only what the
  bridge makes (the file's own type, PDF, CSV for spreadsheets, the original of a PDF) when the editor runs inside Hetu.
* `patches/x2t/`: our change to the converter (19 Dec 2026). `0001-hetu-utf-csv.patch`: in
  `core/UnicodeConverter/UnicodeConverter.cpp`, when ICU cannot convert (it cannot in the WebAssembly build), UTF-8
  and UTF-16 text is written correctly instead of every character being cut to one byte (a CSV lost Arabic, Hindi and
  every other non-Latin letter). `tools/x2t-smoke.cjs` checks the built x2t with `tests/fixtures/unicode.xlsx`.
  `0002-hetu-inline-text.patch` (31 Dec 2026): in `core/OOXML/XlsxFormat/Worksheets/SheetData.cpp`, a spreadsheet cell with its
  text inside it (`inlineStr`, as files made by programs have) or with a formula without a result is no longer taken for an
  empty one: such texts side by side all became the first one. The same smoke check uses `tests/fixtures/inline.xlsx`.
* `tests/bridge.test.mjs`: the bridge's message tests (origin checks, save, export, print, keys, pictures from a file
  with the code of `patches/sdkjs/0003` and no network request), run with
  `node --test tests/` (no packages needed).
* `tools/assemble.mjs`: puts the built parts together. The editor's address sends a strict Content-Security-Policy
  (no inline scripts), so the inline `<script>` blocks of the built pages are moved into files beside them, unchanged.
  The editors' service worker is left out (nothing is cached in the browser), and the bridge wipes the editors' small
  settings from the browser's storage when it starts and when it closes.

## Upstream versions

All parts are ONLYOFFICE 9.3.0 build 140 (tag `v9.3.0.140`), so the editor and the converter use the same file format.
See [UPSTREAM.env](UPSTREAM.env):

| Part | Source | Version |
| --- | --- | --- |
| Editor engine | github.com/ONLYOFFICE/sdkjs | `v9.3.0.140` (33521f0c) + our patches |
| Editor screens | github.com/ONLYOFFICE/web-apps | `v9.3.0.140` (1dbf9a56) + our patch |
| Converter x2t | github.com/cryptpad/onlyoffice-x2t-wasm (ONLYOFFICE core `v9.3.0.140` with the changes to compile it to WebAssembly, by the CryptPad team, AGPL v3) | 96886ff1 + our patch |
| Font list and previews | ONLYOFFICE's own tools in the official image `onlyoffice/documentserver:9.3.0` (pinned by digest), from the fonts of github.com/ONLYOFFICE/core-fonts only | 9.3.0 |

## Build

`.github/workflows/build.yml` (GitHub Actions, Ubuntu) builds everything from source on every push to `main` and on every
pull request (the same build and checks, plus the bridge tests; only `main` makes a release):

1. **x2t**: the Dockerfile of onlyoffice-x2t-wasm at the pinned commit with `patches/x2t` applied
   (`docker build --target output`), cached by commit and patches; then `tools/x2t-smoke.cjs` (a spreadsheet with
   Arabic and Hindi text must give the same text in a UTF-8 CSV);
2. **fonts**: `allfontsgen` and `allthemesgen` from the pinned DocumentServer image, over the core-fonts only;
3. **editor**: web-apps and sdkjs at the pinned commits, our patches applied, built with ONLYOFFICE's own Grunt builds
   (`grunt` in `web-apps/build`, `grunt --level=ADVANCED` in `sdkjs/build`), as ONLYOFFICE's build_tools do;
4. **site**: `tools/assemble.mjs`; the result is uploaded as the workflow artifact and published as a release
   (`v9.3.0.140-hetu.<run>`, a `.tar.gz` and its SHA-256). The Hetu app's deploy takes a release by its tag and
   checks the SHA-256.

The site is `index.html` (the bridge page) and `v/<build>/` (everything else, never changed once published).

## Licence

GNU Affero General Public License version 3, see [LICENSE.txt](LICENSE.txt) and [NOTICE.txt](NOTICE.txt). The
ONLYOFFICE parts keep their own licence headers and notices, including the additional terms under AGPL section 7
(keep the original product logo; no trademark rights). Changes by TRANSMONY Ltd.: Copyright (C) 2026 TRANSMONY Ltd.,
GNU AGPL v3.
