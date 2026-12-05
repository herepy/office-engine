import type { LegacyFormat } from '../../core/legacy'
import type { SlideEl, SlideModel, TextBody } from '../../core/pptx/types'
import { selectionRuns, selectionText, type PptxElementSelection, type PptxSelectionRun, type PptxTextSelection } from '../selection'

/** the text selection inside `root` (the slides drawn, or the text being edited) */
export function buildPptxTextSelection(root: HTMLElement, sourceFormat?: LegacyFormat): PptxTextSelection | null {
  const node = root.getRootNode()
  const shadow = node instanceof ShadowRoot ? (node as ShadowRoot & { getSelection?: () => Selection | null }) : null
  const sel = shadow?.getSelection?.() ?? root.ownerDocument.getSelection()
  if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return null
  const range = sel.getRangeAt(0)
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null

  const text = selectionText(sel.toString())
  const slideIndexes: number[] = []
  for (const slide of root.querySelectorAll<HTMLElement>('[data-slide]')) {
    if (!range.intersectsNode(slide)) continue
    const index = Number(slide.dataset.slide) - 1
    if (Number.isFinite(index) && !slideIndexes.includes(index)) slideIndexes.push(index)
  }
  for (const n of [range.startContainer, range.endContainer]) {
    const el = n instanceof Element ? n : n.parentElement
    const slide = el?.closest<HTMLElement>('[data-slide]')
    const index = slide ? Number(slide.dataset.slide) - 1 : NaN
    if (Number.isFinite(index) && !slideIndexes.includes(index)) slideIndexes.push(index)
  }
  slideIndexes.sort((a, b) => a - b)

  const shapeIds: string[] = []
  for (const shape of root.querySelectorAll<HTMLElement>('[data-sid]')) {
    if (!range.intersectsNode(shape)) continue
    const id = shape.dataset.sid
    if (id !== undefined && !shapeIds.includes(id)) shapeIds.push(id)
  }

  const allRuns: PptxSelectionRun[] = []
  for (const el of root.querySelectorAll<HTMLElement>('[data-o]')) {
    if (!range.intersectsNode(el)) continue
    const runIndex = Number(el.dataset.o)
    if (!Number.isFinite(runIndex)) continue
    const slide = el.closest<HTMLElement>('[data-slide]')
    const slideIndex = slide ? Number(slide.dataset.slide) - 1 : slideIndexes[0] ?? 0
    const shapeId = el.closest<HTMLElement>('[data-sid]')?.dataset.sid
    if (!Number.isFinite(slideIndex)) continue
    allRuns.push({ slideIndex, runIndex, ...(shapeId !== undefined ? { shapeId } : {}) })
  }
  const runs = selectionRuns(allRuns)
  if (!text.text && !runs.runs.length) return null

  return {
    format: 'pptx',
    kind: 'text',
    ...(sourceFormat ? { sourceFormat } : {}),
    text: text.text,
    slideIndexes,
    shapeIds,
    runs: runs.runs,
    truncated: text.truncated || runs.truncated,
  }
}

/** the text of a shape / table, as an element selection carries it */
export function pptxElementText(el: SlideEl): string {
  if (el.t === 'shape') return textOf(el.text)
  if (el.t === 'table') {
    return el.rows
      .map((row) =>
        row.cells
          .filter((cell) => !cell.hidden && cell.text)
          .map((cell) => textOf(cell.text))
          .join('\t'),
      )
      .join('\n')
  }
  return ''
}

function textOf(text: TextBody | undefined): string {
  if (!text) return ''
  return text.paras.map((p) => p.runs.map((r) => (r.br ? '\n' : r.text)).join('')).join('\n')
}

/** the element selected on a slide, from the model */
export function buildPptxElementSelection(model: SlideModel, top: number, sourceFormat?: LegacyFormat): PptxElementSelection | null {
  const index = model.els.findIndex((el) => el.top === top)
  const el = index >= 0 ? model.els[index] : undefined
  if (!el) return null
  const text = selectionText(pptxElementText(el))
  const sid = 'sid' in el ? el.sid : undefined
  return {
    format: 'pptx',
    kind: 'element',
    ...(sourceFormat ? { sourceFormat } : {}),
    slideIndex: model.index,
    elementIndex: index,
    elementType: el.t,
    ...(sid !== undefined ? { shapeId: String(sid) } : {}),
    ...(text.text ? { text: text.text } : {}),
    bounds: { x: el.box.x, y: el.box.y, width: el.box.w, height: el.box.h },
    truncated: text.truncated,
  }
}
