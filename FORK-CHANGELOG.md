# Fork changelog

## 0.20.0-workaide.11

- PPTX preview page tracking reaches the last slide in narrow, tall previews (and small zoom levels) where a centered
  slide is clamped to the bottom of the scroll range: the bottom of the scroll area reads as the last page, the top as
  the first, and explicit `gotoPage` / PageDown navigation keeps its requested page at any viewport ratio or zoom.
- Manually scrolling away, resizing or zooming clears the explicit page request and returns to position-based tracking.

## 0.20.0-workaide.10

- Replacing a non-collapsed selection in the editor keeps the character formatting of the run where the selection
  starts (font, size, bold, etc.) instead of falling back to the paragraph mark's default format. Whole-paragraph
  replacement, multi-line replace/paste (`opInsertRuns`), and selections across runs or paragraphs all keep that look.
- Pending toolbar formatting still wins over the inherited run style; tracked-change and comment marks are not carried
  over to the new text.

## 0.20.0-workaide.9

- The standalone worker (`dist/office-engine.worker.js`) is one file again: its lazy chunks (MathJax among them) are
  inlined. A host serves that worker by itself (workaide does), so a chunk left beside it would never be fetched and a
  display formula would quietly fall back to its linear text in the worker-rendered preview.
- A formula is drawn in the size and colour its own `a:rPr` names (the first one inside the equation), not in the
  paragraph's default: a 30 pt green display formula on a dark card is drawn that way, not 18 pt black.
- Cost: the worker is ~3.4 MB (~1.1 MB gzip) instead of 1.8 MB plus a 1.4 MB chunk; it loads when a document opens.
- Known limits: the library build (`engine.js`, `core.js`) still splits the same chunks, which its host serves as usual.

## 0.20.0-workaide.8

- PPTX Office Math (`a14:m`, the equation PowerPoint keeps in an `mc:Choice`) is read: a run of a paragraph becomes a
  `TRun.math` object (`text` its linear form, `mathml` what the views draw, `display`, `key`), and a shape that holds one
  formula and nothing else gets `TextBody.blockMath`. The OMML is never rewritten: the file keeps it as it was.
- `src/core/math/omml-read.ts` maps OMML to MathML (fractions, scripts, radicals, n-ary operators, delimiters, accents,
  bars, group characters, limits, functions, matrices, equation arrays, boxes, phantoms); an unknown element is taken
  for its content with a warning, a structure with no `m:oMath` is not drawn and the linear text is shown instead.
  `src/core/math/linear.ts` holds the linear form (`docx/omml.ts` re-exports it, DOCX unchanged).
- The DOM draws a formula with the browser's MathML (view mode) and its linear text as an atomic object in the editor;
  `pptx.svg` lays a display formula out with MathJax (`core/draw/math.ts`, loaded on first use, font cache off) and
  converts the SVG to drawing commands. The inline form stays linear text in SVG pages, as PowerPoint's fallback does.
- A text edit keeps formulas: `setText` counts an `mc:AlternateContent` holding an equation as one run (the same
  counting the parser does), clones the original node back, and leaves a paragraph whole if its formula node cannot be
  found. Formulas in table cells take the same path.
- `mathjax-full` is a devDependency; Vite bundles it into a lazily loaded chunk. A build without it (or a formula it
  cannot read) falls back to the linear text, without an error.
- Known limits: inline formulas are linear text in an SVG page (not typeset); group rotation / flipping and other PPTX
  constructs are untouched; `m:sPre` is approximated; MathML Core coverage decides how complex constructs look in the
  DOM; adding or deleting a formula is not offered (a formula is deleted as an object, by removing its run).

## 0.20.0-workaide.7

- A run set in bold on a face that has no bold file is drawn bold in an SVG page. `measureRun` already marks such a run
  `synthetic.bold`; `pageToSvg` now writes a stroke of the fill (`0.027` em, round joins, the run's opacity) in place of
  `font-weight="bold"`, because rasterizers that do not embolden a face (librsvg, as used by `sharp`) drew SimSun bold
  exactly as regular. The stroke was measured against real bold faces (ink ×1.52-1.55) and leaves the advances alone.
- `font-weight="bold"` is no longer written for such a run, so a backend that does embolden it does not embolden twice.
- Known limits: the stroke only approximates a real bold face, whose shapes differ; whether a face has a bold file is
  decided by the `FontBook` the page was laid out with, so a backend that resolves a bold face by family name on its own
  gets the stroke on the regular file instead; synthetic italic still relies on the rasterizer.

## 0.20.0-workaide.6

- PPTX letter spacing is read and applied. `TRun` gains `spc` (pt); the parser reads `rPr/@spc` (1/100 pt) for a run
  and for the levels it inherits from; `pptx/draw.ts` passes it as `RunStyle.letterSpacing` (px), which
  `FontBook.measure` / `layoutText` already knew how to use, so widths, line breaking and glyph advances all carry it.
- A text `DrawItem` carries `letterSpacing`, and `pageToSvg` writes `letter-spacing` on `<text>` next to the per-glyph
  `x` list: rasterizers that ignore per-glyph `x` (librsvg, as used by `sharp`) lay the run out themselves and would
  otherwise drop the spacing, while renderers that honor `x` position every glyph absolutely and leave the trailing
  advance only.
- The React editor applies `letter-spacing` to a run; the editor keeps `spc` through `styleOf` / `toTPara`, and the
  write-back clones the original `rPr`, so an edit never drops it.
- Known limits: kerning and ligatures in an SVG page still depend on the rasterizer's own shaping; `RunStyle` has no
  letter spacing for DOCX, whose `spacing` is applied in the React view only.

## 0.20.0-workaide.4

- `pptx.shapes` now resolves an operation's `top` id anywhere in the slide's shape tree, not only at the top of
  `p:spTree`: the `cNvPr` ids of `sp` / `cxnSp` / `pic` / `graphicFrame` / `grpSp` inside any depth of `p:grpSp` are
  found, with the slide's own shapes still taking precedence.
- `xfrm` and `duplicate` still take page pixels and are written back through every enclosing group's translation and
  scale (outermost first), the transform the parser flattens groups with. `delete`, `order` and `duplicate` act on the
  shape's direct container, so a group child stays in its group.
- Unchanged: the `pptx.shapes` protocol, `SlideEl.top` / `sid`, rendering and `pptx.slide` output; an id that is not
  there is still skipped silently (the collaboration path relies on that).
- Known limits: `pic` and `graphicFrame` inside a group still have no `sid` (the parser gives one to `sp` only), so
  they are reached through their group's id; group rotation / flipping is not modelled, neither when reading nor when
  writing a child box back; `insert` still adds to the top-level `p:spTree`; a zero-sized group cannot be inverted.

## 0.20.0-workaide.3

- Exported `paraSpec`, `inlineSpec` and `tableSpec` from `@p10node/office-engine/core`, and added
  `docx.paraSpec`, `docx.tableSpec` and `docx.inlineSpec` to `DocumentClient.call` (worker and in-thread).
- Exported the editor's pure table-model operations from core: row/column insert and delete, merge/unmerge,
  borders, cell patches, column distribution, `newTable` and `tableFromRows`.
- `tableSpec` now returns `tid: -1` for an original table (named by `item`), keeping the public shape a number.
- Documented `EditOp.anchor/list/remove` and `TableOp.item/tid` semantics.
- Added `scripts/verify-docx-programmatic.mjs` for the Node `worker:false` path.

## 0.20.0-workaide.2

- A `src` change keeps the document shown until the new view has laid out its first stable frame; DOCX, XLSX, PPTX
  and PDF are staged behind it (`opacity: 0`, `inert`, absolute positioning) and swapped in atomically.
- The old `DocumentClient` is retained through the staging window and closed after the swap; a failed load keeps it.
- Rapid source changes abort or discard every staged client except the last; a staged PDF pdf.js cannot read reports
  `onError` and leaves the old view.
- PDF now has `ViewState` (`kind: 'pdf'`, `page`, `offsetY`, `scale`) and `restoreViewState`; `initialViewState` works
  for PDF as well.
- `useDocument` gained an internal optional `retainPrevious` flag; existing callers keep their behavior.

## 0.20.0-workaide.1

Baseline: upstream `v0.20.0` (`d19577fb8c6de8c0e86a5deb83b396d609a077d7`).

### Selection context

- New exported types: `SelectionContext`, `DocxTextSelection`, `XlsxRangeSelection`, `PptxTextSelection`,
  `PptxElementSelection`, `SelectionRun`, `PptxSelectionRun`.
- `DocViewerProps.onSelectionContextChange(context | null)`.
- `ViewerState.selection` and `ViewerController.getSelectionContext()`.
- DOCX: text, 0-based pages, paragraph ids (`data-pid`, falling back to `data-pa`), runs.
- XLSX: sheet, range (merged cells grown), active cell, cell values / formulas / shown text.
- PPTX: text selection and shape/picture/table element selection; text wins over an element; switching slides clears it.
- Files converted from another format keep the OOXML `format` and add `sourceFormat`
  (`doc`, `xls`, `ppt`, `rtf`, `odt`, `ods`, `odp`).
- Limits: 65,536 characters, 1,024 runs, 2,000 cells; `truncated` is set, the JSON structure is kept, nothing throws.

### View state

- New exported type `ViewState` (DOCX page, PPTX slide, XLSX sheet/row/column, with pixel offsets and scale).
- `DocViewerProps.initialViewState`, `onViewStateChange`.
- `ViewerController.getViewState()`, `restoreViewState(state)`.
- DOCX restores through the long-scroll map; XLSX restores a cell plus offset (not a raw `scrollTop`) and can switch sheets;
  PPTX restores a slide plus offset. A state of another kind is ignored; layout waits internally.

### Reload

- `DocViewerProps.preserveViewOnSourceChange` (default `true`): `src` changes keep the old document visible until the
  new one is laid out, then restore the place. `false` restores the old behavior.
- Selection is cleared when the document is replaced. Unsaved changes remain the host's decision.

### Without React

- `<office-viewer>` dispatches `selection` and `viewstate` events; `element.controller` also exposes the new methods
  and `ViewerState.selection`.

### Compatibility

- Existing behavior, editing, saving, undo/redo, comments and collaboration are unchanged for `.docx / .xlsx / .pptx`.
- Legacy Office files remain editable and are saved as OOXML (`.docx / .xlsx / .pptx`), as before.
- New tests: `test/selection.test.ts`, `e2e/selection.spec.ts`, `e2e/viewstate.spec.ts`;
  spike at `../spike/spike.spec.ts`.
