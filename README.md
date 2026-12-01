# DOCX Website Content Checker

A small local Node.js app that compares DOCX content with deployed website pages. It uses Playwright to read each page and Mammoth to extract Word document content.

## 1. Requirements

- Node.js 18 or newer
- Internet access when installing packages and Playwright Chromium

## 2. Install and run

Open a terminal in this project folder and run:

```bash
npm install
npx playwright install chromium
npm start
```

Then open **http://localhost:3000** in your browser.

## 3. Use it

1. Choose a folder containing `.docx` files.
2. The app lists the Word documents it found.
3. Enter the deployed website URL that belongs to each document.
4. Click **Compare content**.
5. Review the matched, modified, missing and extra blocks.

The browser uploads the selected DOCX files to your local Node.js server. The server opens the supplied website URLs with Playwright and returns a report. The documents are held in memory and are not saved to disk.

## 4. Project files

```text
server.js             Starts Express and handles the comparison request
src/extract.js        Extracts readable blocks from DOCX HTML and website HTML
src/compare.js        Finds exact matches and classifies the remaining blocks
public/index.html     The page structure
public/styles.css     The visual styling
public/app.js         Folder selection, URL fields, request and report rendering
```

## 5. How the comparison works

The check runs in both directions.

**Document → website.** Every DOCX sentence is searched for in the page text:
- `matched`: found and visible.
- `hidden`: in the page but not visible (collapsed tab or accordion, `display:none`).
- `modified`: not found exactly, but a page sentence with mostly the same words is not in the document either. Both are shown side by side.
- `missing`: not on the page.
- Whitespace, curly quotes and dashes are normalized. Capitalization, punctuation and wording must match exactly. Title and Description fields are checked against the page title and meta description.
- Exception: text typed entirely in capitals in the document (button labels such as `CHAT NOW`) matches regardless of capitalization, since the capitals are only styling.
- Buttons written side by side on one document line, separated by a tab or 3+ spaces (`GET FREE QUOTE⇥CALL`), are checked as separate items. This also applies to the website → document check.

**Website → document.** Every sentence inside the page's `<main>` is looked up in the document, ignoring capitalization. Anything not found is listed as `extra`, grouped under the section heading it appears below. The shared header and footer are not checked.
- Short text (under 6 words: labels, card titles, buttons) must match a whole line of the document, a part of a line split by `|`, `:` or a dash, or 2–3 consecutive lines joined. So "Durable" is not counted as present just because a document sentence mentions durability. Longer text may appear inside a document sentence.
- Text with fewer than two letters (numbers, star ratings, avatar initials) is skipped. Slider clones and hidden duplicates (mobile-only copies) are skipped. The same text repeated in one section is one item.

**No text.** A page section with no text at all (for example image-only) is reported as `no text`, because the document cannot cover it.

**Section outline.** The Visual tab lists every section of the page, including the ones that match the document (marked OK), so no section silently disappears from the report.

**Style warning.** If the page's stylesheets fail to load (for example a local site whose asset server isn't running), the report warns that the screenshots may look unstyled.

**Visual tab.** For every page section with an issue, the report shows a screenshot of that section with numbered boxes, followed by a table of the issues: blue = extra (content needed), red dashed line = where missing document text belongs, orange = wording differs. The header, footer and floating buttons are hidden in the screenshots. Text inside closed tabs or accordions is marked with a dashed box around the area that contains it. The same text repeated in one section (e.g. 8 "Quick Quote" buttons) is one item with every occurrence boxed.

**Which check to show.** Both checks always run. The switch above the results (*Both checks*, *Document → website*, *Website → document*) only changes what is shown: the counts, the Visual tab, the Detailed report and the exports. Document → website shows Missing and Modified; Website → document shows Extra, Modified and No text (Modified belongs to both, since it is page text worded differently from the document). A section with issues from both checks is captured once per check, so the screenshot never shows boxes from the hidden check. Item numbers stay the same in every view. Switching views is instant; nothing is rerun.

**Not an issue.** Every Missing, Modified, Extra and No text item has a *Not an issue* button (Visual tab and Detailed report) for differences that are fine as they are, such as a "CALL" button that shows the phone number instead. A marked item turns grey with an *Undo* button, stops counting as an issue (counts, section list, "Issues only"), and is listed under the *Not an issue* filter. It stays in the table because its box is already drawn in the screenshot. Marks are saved in this browser per page URL, so the same item is still marked when the page is checked again (an item is the same when its status and text are the same). The Word file and PDF show marked items as grey "NOT AN ISSUE" rows with nothing to do.

**Export.** The Word file and PDF follow the selected view. *Download Word* creates a `.docx` with the screenshots and issue tables, plus an empty "Content to provide" column for the content writer to fill in. *Save as PDF* opens the browser's print dialog with a print layout of the Visual tab (choose "Save as PDF").

**Important:** This is a content checker, not a visual/layout checker. It does not compare images, styling or positioning. Button labels (e.g. "Quick Quote") are listed as `button/link` extras; ignore them if the document isn't expected to contain them.

## 6. Code map

- `server.js`: Express server. Accepts uploaded DOCX files in memory, opens a visible Chromium window, and checks each DOCX against its URL.
- `src/extract.js`: `extractDocxContent()` turns the DOCX into sentences. `checkWebsite()` opens the page, indexes its text, searches and highlights each DOCX sentence, and collects the page's own sentences from `<main>` to find extra content.
- `src/visual.js`: `captureSections()` marks issues on the page and screenshots each affected section.
- `src/export-docx.js`: `buildVisualDocx()` builds the Word report (uses the `docx` package).
- `src/compare.js`: `buildReport()` turns the results into counts and rows, pairing similar missing/extra sentences as `modified`.
- `public/app.js`: Folder selection, URL fields, request and report rendering (uses `textContent`, never `innerHTML`, for page text).

## 7. Current limitations

- DOCX files only; old `.doc` files are not supported.
- Each document needs its own page URL.
- The page must be publicly reachable from the computer running this app (or otherwise accessible to its browser).
- Some sites may require login, block automation, or render content after longer delays. Those pages may need a custom wait condition in `src/extract.js`. The visible browser remains open while each page is loaded and inspected, then closes after the comparison request finishes.
- Website matching searches visible and hidden text in the page DOM so collapsed content can be reported separately, while highlighting only requested matches. HTML entities such as `&amp;`, curly apostrophes and typographic dashes are normalized consistently before matching.
- Use this local tool only with URLs you trust. Playwright visits the URLs you enter.
