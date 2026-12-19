# Keyboard shortcuts in Hetu Office

Hetu Office edits documents, spreadsheets and presentations with the ONLYOFFICE editor, which runs inside the Hetu app as a web page. Most Microsoft Office shortcuts work the same way, some use a different key, and a few are kept by the web browser and never reach the editor. In the tables, "Yes" means it works as in Office, "Different" means ONLYOFFICE uses another key (given in the note), "No" means there is no such shortcut, and "Browser" means the browser takes the key.

Last checked against ONLYOFFICE 9.3.0.140 source, 19 Dec 2026. The rows come from the editor's own key lists (sdkjs word/Editor/Shortcuts.js, cell/model/Shortcuts.js, slide/Editor/Shortcuts.js, and the web-apps screens); they were not all pressed by hand in a browser.

What Hetu Office adds to the editor (bridge/hetu/bridge.js):

* **Ctrl+S / Cmd+S** asks the Hetu app to save (the file is locked and saved in the Vault as a new version). The browser's own Save window never opens inside the editor.
* **Ctrl+P / Cmd+P** opens the editor's print panel; the PDF it makes is handed to the Hetu app, which prints it. File > Download as (Word, Excel or PowerPoint file, PDF, and CSV for spreadsheets) also hands the copy to the Hetu app.
* **F5 and Ctrl+R** that the editor does not use are blocked, so the page does not reload and lose unsaved changes.
* Keys the browser keeps for itself (Ctrl+N, Ctrl+W, Ctrl+T, Ctrl+Tab, Ctrl+PgUp/PgDn in Chrome and Edge) never reach any web page; the tables say what to use instead. When the keyboard is in the Hetu app around the editor (not in the editor), the Hetu app must catch Ctrl+S and Ctrl+P itself.

On a Mac, press Cmd wherever the tables say Ctrl, and Option wherever they say Alt, unless the note says something else.

## Word (documents)

| Key | Action | Works? | Note |
|---|---|---|---|
| Ctrl+B | Bold | Yes | |
| Ctrl+I | Italic | Yes | |
| Ctrl+U | Underline | Yes | |
| Ctrl+Z | Undo | Yes | |
| Ctrl+Y | Redo | Yes | |
| Ctrl+C | Copy | Yes | |
| Ctrl+X | Cut | Yes | |
| Ctrl+V | Paste | Yes | |
| Ctrl+A | Select all | Yes | |
| Ctrl+F | Find | Yes | |
| Ctrl+H | Replace | Yes | On a Mac this is also Ctrl+H, not Cmd+H. |
| Ctrl+K | Insert link | Yes | |
| Ctrl+E | Centre text | Yes | |
| Ctrl+L | Align left | Yes | |
| Ctrl+R | Align right | Yes | The editor takes this key, so the page does not reload. |
| Ctrl+J | Justify | Yes | |
| Ctrl+S | Save | Yes | Saves to the Vault through the Hetu app. The browser's Save window never opens inside the editor. |
| Ctrl+P | Print | Yes | Opens the editor's own print panel (print to PDF). The PDF goes to the Hetu app, which prints it. If the editor does not have the keyboard (you last clicked in the Hetu app around it), the Hetu app must catch Ctrl+P itself. |
| Ctrl+N | New document | Browser | The browser opens a new window. Create new documents in the Hetu app. |
| Ctrl+W | Close document | Browser | The browser closes the tab. Close the document with the Hetu app's close button. |
| Ctrl+T | Hanging indent | Browser | The browser opens a new tab. Use the paragraph indent settings instead. |
| Ctrl+O | Open | No | Open files from the Hetu app. |
| F12 | Save as | Different | Ctrl+Shift+S opens the editor's "Download as" list (File > Download as). The copy goes to the Hetu app, which asks where to keep it. |
| F5 | Go to | No | Hetu Office stops the browser reloading the page (your changes are safe). Use Ctrl+F to find a place. |
| F7 | Spelling check | No | Misspelled words are underlined in red; right-click one for suggestions. |
| Ctrl+D | Font window | No | The editor blocks this key, so nothing happens. |
| Ctrl+Enter | Page break | Yes | |
| Shift+Enter | Line break | Yes | |
| Ctrl+Shift+Enter | Column break | Yes | |
| Ctrl+Shift+> | Bigger font | Different | Use Ctrl+]. |
| Ctrl+Shift+< | Smaller font | Different | Use Ctrl+[. |
| Ctrl+] | Bigger font (1 point) | Yes | |
| Ctrl+[ | Smaller font (1 point) | Yes | |
| Ctrl+= | Subscript | Different | Subscript is Ctrl+. (full stop). Ctrl+= zooms in here. |
| Ctrl+Shift+= | Superscript | Different | Superscript is Ctrl+, (comma). Ctrl+Shift+= does nothing. |
| Ctrl+- | Zoom out | Yes | Ctrl+0 sets zoom to 100%. |
| Ctrl+5 | Strikethrough | Yes | |
| Ctrl+Space | Clear text formatting | Yes | |
| Ctrl+Alt+1 / 2 / 3 | Heading 1 / 2 / 3 | Different | Use Alt+1, Alt+2, Alt+3. Mac: Cmd+Option+1 / 2 / 3. |
| Ctrl+Shift+L | Bullet list | Yes | |
| Ctrl+M / Ctrl+Shift+M | Indent more / less | Yes | |
| Tab / Shift+Tab | Indent or tab / outdent | Yes | In a table, moves to the next or previous cell. |
| Ctrl+Shift+C / Ctrl+Shift+V | Copy / paste formatting | Different | Use Ctrl+Alt+C and Ctrl+Alt+V. Ctrl+Shift+V pastes plain text here. |
| Ctrl+Shift+8 | Show formatting marks | Yes | |
| Ctrl+Shift+Space | Non-breaking space | Yes | |
| Ctrl+Alt+F | Footnote | Yes | |
| Ctrl+Alt+D | Endnote | Yes | |
| Alt+= | Equation | Yes | Mac: Cmd+Option+=. |
| F9 | Update fields | Yes | |
| Alt+H | Add a comment | Yes | ONLYOFFICE key (in Office, Alt+H opens the Home tab). Mac: Cmd+Option+A. |
| Alt+F | File menu | Yes | Mac: Ctrl+Option+F. |
| F1 | Help | No | Help is switched off in Hetu Office. |

## Excel (spreadsheets)

| Key | Action | Works? | Note |
|---|---|---|---|
| Ctrl+B | Bold | Yes | |
| Ctrl+I | Italic | Yes | |
| Ctrl+U | Underline | Yes | |
| Ctrl+5 | Strikethrough | Yes | |
| Ctrl+Z | Undo | Yes | |
| Ctrl+Y | Redo | Yes | |
| Ctrl+C | Copy | Yes | |
| Ctrl+X | Cut | Yes | |
| Ctrl+V | Paste | Yes | |
| Ctrl+A | Select all | Yes | |
| Ctrl+F | Find | Yes | |
| Ctrl+H | Replace | Yes | On a Mac this is also Ctrl+H, not Cmd+H. |
| Ctrl+K | Insert link | Yes | |
| Ctrl+E | Flash Fill | No | Not available. Inside a text box, Ctrl+E centres the text. |
| Ctrl+L | Create table | Yes | Formats the selected range as a table. |
| Ctrl+T | Create table | Browser | The browser opens a new tab. Use Ctrl+L. |
| Ctrl+R | Fill right | No | Not available; Hetu Office stops the browser reloading the page. Drag the small square at the corner of the selection instead. |
| Ctrl+D | Fill down | No | The editor blocks this key, so nothing happens. Drag the corner square, or type a value and press Ctrl+Enter to fill the whole selection. |
| Ctrl+S | Save | Yes | Saves to the Vault through the Hetu app. The browser's Save window never opens inside the editor. |
| Ctrl+P | Print | Yes | Opens the editor's own print panel (print to PDF). The PDF goes to the Hetu app, which prints it. If the editor does not have the keyboard (you last clicked in the Hetu app around it), the Hetu app must catch Ctrl+P itself. |
| Ctrl+N | New workbook | Browser | The browser opens a new window. Create new spreadsheets in the Hetu app. |
| Ctrl+W | Close workbook | Browser | The browser closes the tab. Close the file with the Hetu app's close button. |
| Ctrl+O | Open | No | Open files from the Hetu app. |
| F12 | Save as | Different | Ctrl+Shift+S opens the editor's "Download as" list (File > Download as). The copy goes to the Hetu app, which asks where to keep it. |
| F5 | Go to | No | Hetu Office stops the browser reloading the page (your changes are safe). Type a cell address in the name box left of the formula bar instead. |
| F2 | Edit cell | Yes | |
| Alt+Enter | New line in a cell | Yes | |
| Ctrl+Enter | Fill selection with the typed value | Yes | |
| Ctrl+Arrow | Jump to edge of data | Yes | |
| Ctrl+Shift+Arrow | Select to edge of data | Yes | |
| Ctrl+Home / Ctrl+End | First cell / last used cell | Yes | |
| Ctrl+Space | Select column | Yes | |
| Shift+Space | Select row | Yes | |
| Ctrl+Shift+= | Insert cells, rows or columns | Yes | |
| Ctrl+- | Delete cells, rows or columns | Different | Use Ctrl+Shift+-. Ctrl+- zooms out here. |
| Ctrl+= | Zoom in | Yes | ONLYOFFICE key. Ctrl+0 sets zoom to 100%. |
| Ctrl+Shift+L | Filter on / off | Yes | |
| Alt+Down | Open filter list | Yes | |
| Alt+= | AutoSum | Yes | Mac: Cmd+Option+=. |
| Ctrl+; | Insert today's date | Yes | |
| Ctrl+Shift+; | Insert current time | Yes | |
| Ctrl+1 | Format cells | Yes | Opens the number format window. |
| Ctrl+Shift+1 / 2 / 3 / 4 / 5 / 6 | Number / time / date / currency / percent / scientific format | Yes | |
| Ctrl+Shift+` | General format | Yes | |
| Ctrl+` | Show formulas | Yes | |
| F4 | Switch $ (absolute reference) | Yes | Works while typing a formula. It does not repeat the last action. |
| F9 / Shift+F9 | Recalculate all / this sheet | Yes | |
| Shift+F3 | Insert function | Yes | |
| Shift+F11 | Insert sheet | No | Use the + button next to the sheet tabs. |
| Ctrl+PgUp / Ctrl+PgDn | Previous / next sheet | Browser | The browser switches its own tabs. Use Alt+PgUp / Alt+PgDn (ONLYOFFICE keys) or click the sheet tabs. |
| Ctrl+] / Ctrl+[ | Bigger / smaller font | Yes | |
| Alt+H | Add a comment | Yes | ONLYOFFICE key (in Office, Alt+H opens the Home tab). Mac: Cmd+Option+A. |
| Alt+F | File menu | Yes | Mac: Ctrl+Option+F. |
| F1 | Help | No | Help is switched off in Hetu Office. |

## PowerPoint (presentations)

| Key | Action | Works? | Note |
|---|---|---|---|
| Ctrl+B | Bold | Yes | |
| Ctrl+I | Italic | Yes | |
| Ctrl+U | Underline | Yes | |
| Ctrl+5 | Strikethrough | Yes | |
| Ctrl+Z | Undo | Yes | |
| Ctrl+Y | Redo | Yes | |
| Ctrl+C | Copy | Yes | |
| Ctrl+X | Cut | Yes | |
| Ctrl+V | Paste | Yes | |
| Ctrl+A | Select all | Yes | |
| Ctrl+F | Find | Yes | |
| Ctrl+H | Replace | Yes | On a Mac this is also Ctrl+H, not Cmd+H. |
| Ctrl+K | Insert link | Yes | |
| Ctrl+E | Centre text | Yes | |
| Ctrl+L | Align left | Yes | |
| Ctrl+R | Align right | Yes | The editor takes this key, so the page does not reload. |
| Ctrl+J | Justify | Yes | |
| Ctrl+S | Save | Yes | Saves to the Vault through the Hetu app. The browser's Save window never opens inside the editor. |
| Ctrl+P | Print | Yes | Opens the editor's own print panel (print to PDF). The PDF goes to the Hetu app, which prints it. If the editor does not have the keyboard (you last clicked in the Hetu app around it), the Hetu app must catch Ctrl+P itself. |
| Ctrl+N | New presentation | Browser | The browser opens a new window. Create new presentations in the Hetu app. |
| Ctrl+W | Close presentation | Browser | The browser closes the tab. Close the file with the Hetu app's close button. |
| Ctrl+T | Font window | Browser | The browser opens a new tab. Use the font controls on the Home tab. |
| Ctrl+O | Open | No | Open files from the Hetu app. |
| F12 | Save as | Different | Ctrl+Shift+S opens the editor's "Download as" list (File > Download as). The copy goes to the Hetu app, which asks where to keep it. |
| Ctrl+M | New slide | Yes | While typing in a text box, Ctrl+M indents the text instead. |
| Ctrl+D | Duplicate | Yes | Duplicates the selected object, or the slide if nothing on it is selected. |
| F5 | Slide show from the start | Different | Use Ctrl+F5 (Mac: Cmd+Shift+Enter). Plain F5 does nothing (Hetu Office stops the browser reloading the page). |
| Shift+F5 | Slide show from this slide | No | Does nothing (Hetu Office stops the browser reloading the page). Use "Show from Current Slide" on the slide show button's menu. |
| Ctrl+G | Group | Yes | |
| Ctrl+Shift+G | Ungroup | Yes | |
| Ctrl+Shift+> | Bigger font | Different | Use Ctrl+]. |
| Ctrl+Shift+< | Smaller font | Different | Use Ctrl+[. |
| Ctrl+Shift+L | Bullet list | Yes | |
| Tab / Shift+Tab | Indent / outdent a bullet | Yes | |
| Ctrl+Shift+C / Ctrl+Shift+V | Copy / paste formatting | Different | Use Ctrl+Alt+C and Ctrl+Alt+V. Ctrl+Shift+V pastes plain text here. |
| Ctrl+= / Ctrl+- | Zoom in / out | Yes | ONLYOFFICE keys. Ctrl+0 sets zoom to 100%. |
| Ctrl+Up / Ctrl+Down | Move slide up / down | Yes | Ctrl+Shift+Up / Down moves it to the start / end. |
| Ctrl+Enter | Next text placeholder | Yes | |
| Home / End | First / last slide | Yes | When the slide list has focus. |
| Alt+H | Add a comment | Yes | ONLYOFFICE key (in Office, Alt+H opens the Home tab). Mac: Cmd+Option+A. |
| Alt+F | File menu | Yes | Mac: Ctrl+Option+F. |
| F1 | Help | No | Help is switched off in Hetu Office. |
