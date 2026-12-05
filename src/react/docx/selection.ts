import type { LegacyFormat } from '../../core/legacy'
import { MAX_SELECTION_RUNS, selectionRuns, selectionText, type DocxTextSelection } from '../selection'

/** the DOM selection inside `root` (the pages of a document), as a host can use it */
export function buildDocxSelection(root: HTMLElement, sourceFormat?: LegacyFormat): DocxTextSelection | null {
  const node = root.getRootNode()
  // shadow roots have their own selection in Chromium; the document's is the fallback everywhere else
  const shadow = node instanceof ShadowRoot ? (node as ShadowRoot & { getSelection?: () => Selection | null }) : null
  const sel = shadow?.getSelection?.() ?? root.ownerDocument.getSelection()
  if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return null
  const range = sel.getRangeAt(0)
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null

  const text = selectionText(sel.toString())
  const pageIndexes: number[] = []
  for (const page of root.querySelectorAll<HTMLElement>('.de-page[data-page]')) {
    if (!range.intersectsNode(page)) continue
    const index = Number(page.dataset.page) - 1
    if (Number.isFinite(index) && !pageIndexes.includes(index)) pageIndexes.push(index)
  }
  // a selection that starts or ends in a page's margin still belongs to that page
  for (const n of [range.startContainer, range.endContainer]) {
    const el = n instanceof Element ? n : n.parentElement
    const page = el?.closest<HTMLElement>('.de-page[data-page]')
    const index = page ? Number(page.dataset.page) - 1 : NaN
    if (Number.isFinite(index) && !pageIndexes.includes(index)) pageIndexes.push(index)
  }
  pageIndexes.sort((a, b) => a - b)

  const paragraphIds: string[] = []
  for (const el of root.querySelectorAll<HTMLElement>('[data-pid], [data-pa]')) {
    if (!range.intersectsNode(el)) continue
    // an address (`3.1.2.0` in a table) is not a paragraph id; only paragraphs with one have a model id
    const id = el.dataset.pid ?? el.dataset.pa
    if (id !== undefined && !paragraphIds.includes(id)) paragraphIds.push(id)
  }
  const paragraphs = paragraphIds.slice(0, MAX_SELECTION_RUNS)

  const allRuns = []
  for (const el of root.querySelectorAll<HTMLElement>('[data-o]')) {
    if (!range.intersectsNode(el)) continue
    const runIndex = Number(el.dataset.o)
    if (!Number.isFinite(runIndex)) continue
    const paragraph = el.closest<HTMLElement>('[data-pid], [data-pa]')
    const paragraphId = paragraph?.dataset.pid ?? paragraph?.dataset.pa
    const page = el.closest<HTMLElement>('.de-page[data-page]')
    const pageIndex = page ? Number(page.dataset.page) - 1 : pageIndexes[0] ?? 0
    if (!Number.isFinite(pageIndex)) continue
    allRuns.push({ pageIndex, runIndex, ...(paragraphId !== undefined ? { paragraphId } : {}) })
  }
  const runs = selectionRuns(allRuns)
  if (!text.text && !runs.runs.length) return null
  const reasons: Array<'text' | 'runs'> = []
  if (text.truncated) reasons.push('text')
  if (runs.truncated) reasons.push('runs')

  return {
    format: 'docx',
    kind: 'text',
    ...(sourceFormat ? { sourceFormat } : {}),
    text: text.text,
    pageIndexes,
    paragraphIds: paragraphs,
    runs: runs.runs,
    truncated: text.truncated || runs.truncated,
    truncationReasons: reasons,
  }
}
