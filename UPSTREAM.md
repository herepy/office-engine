# Upstream baseline

- Package: `@p10node/office-engine`
- Baseline tag: `v0.20.0`
- Baseline commit: `d19577fb8c6de8c0e86a5deb83b396d609a077d7`
- Upstream remote: `upstream` → `https://github.com/p10node/office-engine.git`
- Fork branch: `workaide`
- Fork version: `0.20.0-workaide.1`
- License: MIT, kept as upstream (`LICENSE`)

## Patches

| Capability | Main files |
|---|---|
| `SelectionContext` and `ViewState` public types | `src/react/selection.ts`, `src/react/controller.ts`, `src/index.ts` |
| DOCX selection (preview + edit), page/offset view state | `src/react/docx/DocxView.tsx`, `src/react/docx/render.tsx`, `src/react/docx/selection.ts` |
| XLSX selection (cells, ranges, formulas), sheet/cell/offset view state | `src/react/xlsx/XlsxView.tsx`, `src/react/xlsx/selection.ts` |
| PPTX text / element selection, slide/offset view state | `src/react/pptx/PptxView.tsx`, `src/react/pptx/Slide.tsx`, `src/react/pptx/selection.ts` |
| Source swap keeps the view until the new document is laid out | `src/react/DocViewer.tsx`, `src/react/useDocument.ts` |
| Embed events (`selection`, `viewstate`) | `src/embed.ts` |

Do not edit `dist/`; rebuild it with `bun run build`.

## Upgrading upstream

```bash
git fetch upstream
git switch workaide
git rebase vX.Y.Z
bun install
bun run typecheck
bun test
bun run build
cd .. && bun test ../spike/spike.spec.ts --timeout 90000   # from office-engine
```

After a rebase, run these first:

- DOCX / XLSX / PPTX selection in preview and edit mode;
- legacy `.doc / .xls / .ppt` selection and `sourceFormat`;
- `getViewState()` / `restoreViewState()` and `src` swap position;
- `spike/spike.spec.ts`.

If upstream adds its own selection / view-state API, prefer it and remove the matching local patch.
