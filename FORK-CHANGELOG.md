# Fork changelog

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
