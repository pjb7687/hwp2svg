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

`gaps` lists everything the OWPML could not take — a table the edit added that
no table of the original has the grid of, a row with no row of the same cells
to be made from or one a merged cell runs through, an image that is linked
rather than embedded or has no size. It is never empty silently: show it to
whoever is about to send the document on.

**Tables.** A row the edit added is a copy of a row with the same cells, a row
it removed is taken out, and the table's `rowCnt` and every cell's `rowAddr`
are rewritten to match; neither is done across a merged cell. A table the edit
added is a copy of one of the original's tables with the same grid, since the
widths, borders and fills come from the model. A `<td>`'s `height` and
`padding` become the cell's `cellSz` height and `cellMargin`.

**Formatting.** With a `measurement`, the browser's computed style of every
edited paragraph is carried too: each run takes a character shape (`hh:charPr`)
with the edit's font, size, weight, slant, underline, colour and letter
spacing, and each paragraph a paragraph shape (`hh:paraPr`) with its alignment,
margins, indent and line spacing. A shape that has to change is a copy of the
one it replaces with only the differing properties rewritten, so everything HTML
cannot say is kept; a paragraph the edit left alone keeps its shapes. A forced
page break (`break-before: page`) becomes the paragraph's `pageBreak`.

**Tables that outgrow their page.** 한글 never breaks a table laid out as a
character (`treatAsChar="1"`) across pages, whatever its `pageBreak`: one that no
longer fits moves whole to the next page. With a `measurement`, the measured
flow is paginated as print does it, and a treat-as-char table that runs past the
end of the page it starts on is released the way 한글's table properties do it:
`treatAsChar="0"`, `textWrap="TOP_AND_BOTTOM"`, placed at its paragraph
(`vertRelTo="PARA"`, `vertOffset="0"`, `flowWithText="1"`) across the column on
the side its paragraph's alignment put it, breaking between rows
(`pageBreak="CELL"`). A table that fits, or one set never to break
(`pageBreak="NONE"`), is left as the form had it.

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

### What HTML can be written back

`checkHtml` returns everything in a document that `applyHtml` cannot carry, each
with where it is, what it is, why it cannot be carried and what to write instead.
`normalizeHtml` applies the corrections that cannot change what the document
says. An editor can refuse a change the check reports rather than discover it at
save time.

```typescript
import { checkHtml, normalizeHtml } from 'hwp-to-svg';
const violations = checkHtml(edited);   // [] when all of it can be written back
```

The rules are derived from what the writer reads, which is narrow: the block
structure, each paragraph's text, its line breaks and its pictures. Fonts,
sizes, colours, alignment, line spacing, borders and cell widths all come from
the original document's own OWPML and never from the HTML, so there is no rule
about them — changing them in the HTML cannot reach the `.hwpx` either way. What
is refused:

- a block element inside a paragraph, or a table inside one: one paragraph of
  the document is one paragraph element
- an element with nothing a document can hold (`<svg>`, `<canvas>`, `<iframe>`,
  form controls)
- `display:flex|grid`, `position:absolute|fixed|sticky`, `float`, `transform`,
  `column-count`: a document lays blocks out one after another
- a picture that is linked rather than embedded, or sized in a unit that does
  not convert exactly
- markup that cannot be parsed

`renderHtml`'s own output passes the check, which is how the rules are kept
honest: a rule the renderer breaks is a rule that describes a preference rather
than the format. Two cases prove the point and are not flagged — the flex row a
side caption sits in (`hp:caption` keeps the table's side) and a cell's
background image (`hc:imgBrush`).

## Fonts

The SVG output references fonts by name rather than embedding them. Install the
required Korean fonts system-wide for correct rendering:

```bash
cp fonts/*.TTF ~/.local/share/fonts/
fc-cache -f
```

## License

MIT
