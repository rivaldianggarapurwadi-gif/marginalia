# Marginalia

A desktop-first study workspace for PDFs. Open a lecture deck or paper, highlight it, attach notes to exact passages or regions, and let each page's margin grow to fit what you write. The original PDF is never modified; annotations live in a separate layer.

## Features
- Open PDFs and PowerPoint slides (.pptx). Slides are converted to pages on import, with real text, so you highlight, search and annotate them exactly like a PDF
- Add files from a shared Google Drive folder (button **Drive**): paste a folder link shared as "Anyone with the link", tick files (subfolders included) and they are copied into the library. PDFs, PowerPoint and Google Slides/Docs/Sheets (exported as PDF) are supported; the list shows what is already added or changed in Drive
- Two reading marks per file: **Last read** is saved automatically as you scroll and the file reopens there; the **Bookmark** (toolbar button or <kbd>B</kbd>) is a ribbon on the page you choose and stays until you move or remove it. Both show under the file name in the library
- Delete a file from the library with the trash icon next to its name (always visible on touch screens). Its notes go with it, and the toast offers Undo
- Pinch with two fingers (tablets, phones) or on a trackpad to zoom; ⌘+ / ⌘− and the toolbar buttons work too
- Highlight tool (<kbd>H</kbd>): drag across words, or tap one word, and the highlight snaps to whole words. Made for touch screens; tap a highlight to recolour it, add a note or remove it
- Highlight text in four colours; attach a Note, Question or Key concept to any selection
- Area tool for notes on diagrams, plus a pen and eraser
- Sticky notes placed right on the page: drag to move, resize, recolor, minimize, or send any margin note to the page and back
- Sticky format panel (Aa): size presets S–XL plus free corner resize, four shapes (folded, square, rounded, circle) and text size from 9 to 32 pt
- Per-page margins you can fold, resize, or write in directly; pages extend downward when notes overflow
- Leader lines link every note to its anchor
- Search and filter all annotations across files, then jump back to the source
- Find in document (⌘F, ⌘G / ⇧⌘G for next / previous) with every match highlighted on the page
- Undo/redo, "Original only" view, copy notes as Markdown
- Local-first: PDFs and notes are stored in the browser (IndexedDB)

### Google Drive
The Drive dialog uses the Google Drive API with an API key, which only reads files that are already shared publicly. Create one once: enable the [Google Drive API](https://console.cloud.google.com/apis/library/drive.googleapis.com), then **Credentials → Create credentials → API key** (optionally restrict it to the Drive API; leave Application restrictions on None so it works in the installed app and the Mac app). The key and folder link are saved on each device.

### PowerPoint support
The conversion runs in the browser (`pptx.js`), so it works offline. It draws text boxes and placeholders with their master and layout styles, shapes, pictures, groups, tables, SmartArt and backgrounds. Charts, video and EMF/WMF pictures are left out (you are told how many). Fonts are mapped to Helvetica, Times or Courier, so line breaks can differ slightly from PowerPoint. Older binary `.ppt` files are not supported: save them as `.pptx` or PDF first.

## Run locally
```bash
npm start
```
Then open http://localhost:3000.

## Deploy
Deployed on Railway with `npm start` (no dependencies). Railway sets `PORT` automatically.

## Android tablet (and phones)
Marginalia installs as an offline app (PWA) from any HTTPS address. The GitHub Pages workflow publishes it to `https://<user>.github.io/marginalia/` on every push to `main`.

1. One-time setup: on GitHub open **Settings → Pages** and set **Source** to **GitHub Actions**, then re-run the *Deploy to GitHub Pages* workflow (Actions tab).
2. On the tablet, open the Pages URL in Chrome, tap **⋮ → Add to Home screen → Install**.
3. Launch Marginalia from the home screen. It opens full screen and works with no connection; PDFs and notes stay on the tablet.

Notes are stored per device, so a PDF annotated on the Mac does not appear on the tablet. Use *Copy notes* or the PDF export to move work across.

To run it from the tablet itself instead, install [Termux](https://f-droid.org/packages/com.termux/), then `pkg install nodejs git`, clone the repo, `npm start`, and open http://localhost:3000 in Chrome.

## Mac app
The `desktop/` folder wraps the same page in Electron so it runs as a normal Mac app, fully offline (pdf.js and jsPDF are bundled in `vendor/`). Notes are stored in `~/Library/Application Support/Marginalia`.

```bash
cd desktop
npm install
npm start          # run without packaging
npm run dist       # build desktop/dist/mac-arm64/Marginalia.app
```
The build is unsigned. To install it locally, ad-hoc sign it and copy it to Applications:
```bash
codesign --force --deep -s - dist/mac-arm64/Marginalia.app
ditto dist/mac-arm64/Marginalia.app /Applications/Marginalia.app
```
