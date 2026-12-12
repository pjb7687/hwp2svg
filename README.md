# hwp-to-svg

A pure JavaScript/TypeScript implementation to convert Korean HWP/HWPX (한글) documents to SVG (one SVG per page), semantic HTML, or HWPX format.

## Installation

```bash
npm install hwp-to-svg
```

## CLI Usage

### HWP/HWPX → SVG

```bash
# Convert all pages
hwp2svg document.hwp -o output/

# Convert specific pages
hwp2svg document.hwpx -o output/ -p 0-2
hwp2svg document.hwp -o output/ -p 0,2,4
```

### HWP/HWPX → HTML

```bash
hwp2html document.hwp
hwp2html document.hwpx -o output.html
hwp2html document.hwp --fragment       # emit body markup only
hwp2html document.hwp --title "My doc"
```

Table captions keep the side the document gives them: a top or bottom caption is
the table's `<caption data-hwp-caption="top|bottom">` (with `caption-side` and the
caption gap as padding); a left or right caption sits beside the table in a
`div.hwp-captioned` flex row.

### HWP → HWPX

```bash
hwp2hwpx document.hwp
hwp2hwpx document.hwp -o output.hwpx
```

## API Usage

```typescript
import { HwpxDocument } from 'hwp-to-svg';

const data = await fs.readFile('document.hwp');
const doc = await HwpxDocument.open(data.buffer);
const pages = doc.renderAllPages();       // string[] of SVG, one per page
const html  = doc.renderHtml();           // full HTML document string
await doc.close();
```

Both `hwp2svg` and `hwp2html` transparently accept `.hwp` or `.hwpx` — the
input format is detected by content.

### Editing as HTML, saving as HWPX

`renderHtml()` produces an editable document; `applyHtml()` carries the edits
back into the original's OWPML and returns `.hwpx` bytes. The edit is matched
by structure — tables, rows and cells anchor it, and inside a cell paragraphs
are matched by text — so a paragraph may be changed, split, joined or deleted.

```typescript
const doc   = await HwpxDocument.open(data.buffer);
const html  = doc.renderHtml();
const edited = fillIn(html);

const { bytes, gaps, applied } = await doc.applyHtml(edited, { measurement });
await fs.writeFile('document.hwpx', bytes);
```

`gaps` lists everything the OWPML could not take — a table the edit added, a
row the grid has no place for, an image that is linked rather than embedded or
states no exact size. It is never empty silently: show it to whoever is about
to send the document on.

**Pictures.** An `<img>` with a `data:` URI and an explicit size (`mm`, `pt` or
`px`) is written in: its bytes go to `BinData/`, an `<opf:item ... isEmbeded="1">`
naming that file goes into `Contents/content.hpf`, and the `<hp:pic>` in the
text refers to it by that item's id. A reader needs all three. The extension
comes from the bytes' own signature, never from what the URI claims. Pictures a
converted document already carried are registered the same way, so they survive
a plain `hwp2hwpx` conversion too. `header.xml` lists none of them: see
`WRITE_BIN_DATA_LIST` in `src/hwp/hwp-xml.ts` for why, and to turn it on. The written bytes are reopened and
checked before they are returned, and `applyHtml` throws rather than hand back
a document that did not survive being written.

**Line layout.** OWPML caches each paragraph's line breaks, and `textpos` on
each `<hp:lineseg>` is the character offset its line starts at. Leave that
cache in place after changing the text and the paragraph draws on its old line
positions; the wrap cannot be recomputed without the real font metrics. So a
host measures it: run `MEASURE_SCRIPT` over the same HTML in a browser and pass
the result as `measurement`.

```typescript
import { MEASURE_SCRIPT } from 'hwp-to-svg';
const measurement = await page.evaluate(MEASURE_SCRIPT);   // after document.fonts.ready
```

Without a `measurement`, or with `{ lineLayout: 'none' }`, no layout is written
at all and the reader lays every paragraph out itself — which is also the
remedy for a paragraph whose text changed, and the setting to fall back to if a
reader ever disagrees with the measured positions. The default is
`DEFAULT_LINE_LAYOUT` in `src/index.ts`.

A measurement is taken as one continuous flow, while OWPML counts a line's
position from the top of its own page, so no positions are written for a
document taller than one page; that is reported in `gaps`.

## Fonts

The SVG output references fonts by name rather than embedding them. Install the
required Korean fonts system-wide for correct rendering:

```bash
cp fonts/*.TTF ~/.local/share/fonts/
fc-cache -f
```

## License

MIT
