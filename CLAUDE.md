# Hetu Office editor: notes for whoever changes this repo

**What it is:** the Word/Excel/PowerPoint editor of the Hetu app (transmony-hub/mygalaxy), based on ONLYOFFICE 9.3.0.140
(AGPL v3). The file never leaves the browser; there is no document server. See README.md for how it works.

## Where things are
* `bridge/hetu/bridge.js`: the page the app frames. Its message list (both ways) is at the top of the file. The app
  side is `app/lib/platform/office_frame_web.dart` and `mgOffice` in `app/web/mg_web.js` of transmony-hub/mygalaxy.
* `patches/sdkjs/`: our changes to the editor (three hooks, each a no-op without the bridge: socket, Download as /
  Print, pictures from a file). `patches/web-apps/`:
  Download as lists only the bridge's formats inside Hetu. `patches/x2t/`: our
  change to the converter (UTF-8 / UTF-16 text without ICU, for CSV).
* `bridge/hetu/ask.js` (29 Dec 2026): the "Ask Hetu" bar's part in the file: read the text, apply what the person accepted
  as ONE undo step, take it back. Only fixed program text runs in the editor; the app's data goes in as JSON. After a change
  run `tests/engine/ask.engine.mjs` (the real engine from its public source, in Chrome; its first lines say how).
* `bridge/hetu/together.js` (30 Dec 2026): several people in one file. The rules of DocumentServer 9.3.0.140 (AGPL) as a machine
  that gives the same result in every browser: no clock, no chance, nothing from outside the numbered messages. With a new
  editor version compare them again with its document server. After a change: `node --test tests/*.test.mjs`, then the two
  real pages of `tests/live/together.live.mjs` (its first lines say how). An old and a new build never open one file together.
* 31 Dec 2026: the editor takes no key while it waits for its server, so `bridge.js` ("no waiting for the line while somebody
  types") answers at once what the Room already knows. Never put a slow answer back there: `5 Enter 7 Enter` became 57 in one
  cell. `tests/live-bridge.test.mjs` (two pages, the real rules, no browser), `tests/live/many.live.mjs` (3 and 4 people, long files,
  a minute without a line; its files: `tests/live/make-files.py`). "Ask Hetu" answers "format" while several people have the file open.
* `tools/assemble.mjs`, `.github/workflows/build.yml`: build and checks. `tests/bridge.test.mjs`: bridge tests.
  `tools/x2t-smoke.cjs`: checks a built x2t (CSV keeps Arabic and Hindi; texts inside the cells, patches/x2t/0002).

## Owner decisions
* 10 Dec 2026: no document server; the server never sees document contents. No storage in the browser, no
  navigation, no network except this editor's own files.
* 19 Dec 2026 (Mukul): files work like MS Office: Ctrl+S saves (through the app), Download as (own type, PDF, CSV for
  sheets) and Print make the copy in the browser and hand it to the app (`exported`). docs/SHORTCUTS.md lists the keys.

* 28 Dec 2026 (Mukul, picture approved 22:23): "Ask Hetu" in Hetu Docs, Sheets and Slides. Nothing in the file changes before
  the person presses "Use it"; the text goes to the app only when the person asks.

## How to test and release
* `node --test tests/` (no packages). Every pull request runs the full build in GitHub Actions.
* A merge to `main` publishes a release `v9.3.0.140-hetu.<run>`. The Hetu app uses it only after its
  `infra/office-editor-release.json` is changed to that tag and SHA-256 (a pull request in transmony-hub/mygalaxy).

## Never
* Never remove the ONLYOFFICE notices, the logo, NOTICE.txt or the always-visible licence line (AGPL 7(b), 13).
* Never send a message to "*" or accept one from an origin outside `bridge/hetu/origins.js`.
* Never upload a document or a copy of it anywhere; never use localStorage, IndexedDB or Cache for document data.
