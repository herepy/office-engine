import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** the last selection context the viewer published, once `check` passes on it */
async function lastSelection(v: Viewer, check = 'true'): Promise<any> {
  await v.page.waitForFunction(
    (check) => {
      const e = [...window.__events].reverse().find((e) => e.type === 'selection')
      const c = e?.context
      return !!c && new Function('c', `return ${check}`)(c)
    },
    check,
    { timeout: 15_000 },
  )
  return v.page.evaluate(() => [...window.__events].reverse().find((e) => e.type === 'selection')!.context)
}

/** selects the first text node of the slides that holds `text` */
async function selectSlideText(v: Viewer, text: string) {
  const ok = await v.page.evaluate((text) => {
    const root = document.querySelector<HTMLElement>('.de-slide-frame') ?? document.querySelector<HTMLElement>('.de-slide-inner')
    if (!root) return false
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const i = n.textContent!.indexOf(text)
      if (i < 0 || n.parentElement?.closest('[contenteditable=false]')) continue
      const r = document.createRange()
      r.setStart(n, i)
      r.setEnd(n, i + text.length)
      const sel = getSelection()!
      sel.removeAllRanges()
      sel.addRange(r)
      return true
    }
    return false
  }, text)
  expect(ok).toBe(true)
  await v.page.waitForTimeout(120)
}

describe('selection context', () => {
  test('docx: text, pages, paragraphs and runs in view and edit modes', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.selectText('Highlights')
    const preview = await lastSelection(v, "c.format === 'docx' && c.text.includes('Highlights')")
    expect(preview.kind).toBe('text')
    expect(preview.pageIndexes[0]).toBeGreaterThanOrEqual(0)
    expect(preview.paragraphIds.length).toBeGreaterThan(0)
    expect(preview.runs.length).toBeGreaterThan(0)
    expect(preview.truncated).toBe(false)

    await v.edit()
    await v.selectText('Highlights')
    const editing = await lastSelection(v, "c.format === 'docx' && c.text.includes('Highlights')")
    expect(editing.pageIndexes).toEqual(preview.pageIndexes)
    expect(editing.paragraphIds).toEqual(preview.paragraphIds)
    expect(v.errors).toEqual([])
  })

  test('docx: a Word 97 document keeps its source format', async () => {
    const v = await viewer({ src: 'samples/sample.doc' })
    await v.selectText('Quarterly Report')
    const c = await lastSelection(v, "c.format === 'docx' && c.text.includes('Quarterly Report')")
    expect(c.sourceFormat).toBe('doc')
    expect(v.errors).toEqual([])
  })

  test('xlsx: a cell, a range and a formula, in view and edit modes', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx' })
    await v.clickCell('A1')
    const cell = await lastSelection(v, "c.format === 'xlsx' && c.activeCell.row === 0 && c.activeCell.column === 0 && c.cells.length > 0")
    expect(cell.sheetIndex).toBe(0)
    expect(cell.sheetName).toBeTruthy()
    expect(cell.cells.some((x: { address: string }) => x.address === 'A1')).toBe(true)

    await v.selectRange('A3', 'B4')
    const range = await lastSelection(v, "c.format === 'xlsx' && c.range.r0 === 2 && c.range.c0 === 0 && c.cells.length >= 4")
    expect(range.cells.length).toBeGreaterThanOrEqual(4)
    expect(range.cells.some((x: { address: string }) => x.address === 'A3')).toBe(true)

    // a formula: its value and its text
    await v.clickCell('E3')
    const formula = await lastSelection(v, "c.format === 'xlsx' && c.activeCell.row === 2 && c.activeCell.column === 4 && c.cells.length > 0")
    const e3 = formula.cells.find((x: { address: string }) => x.address === 'E3')
    expect(e3?.formula?.startsWith('=')).toBe(true)
    expect(e3?.displayText).not.toBe('')

    await v.edit()
    await v.clickCell('A1')
    const edited = await lastSelection(v, "c.format === 'xlsx' && c.activeCell.row === 0 && c.activeCell.column === 0 && c.cells.length > 0")
    expect(edited.cells.some((x: { address: string }) => x.address === 'A1')).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('xlsx: an Excel 97 workbook keeps its source format and sheets', async () => {
    const v = await viewer({ src: 'samples/sample.xls' })
    await v.clickCell('A1')
    const c = await lastSelection(v, "c.format === 'xlsx' && c.cells.length > 0")
    expect(c.sourceFormat).toBe('xls')
    expect(c.sheetName).toBe('Sales')
    expect(v.errors).toEqual([])
  })

  test('pptx: text, a table cell and a selected shape', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    await selectSlideText(v, 'office-engine')
    const text = await lastSelection(v, "c.format === 'pptx' && c.kind === 'text'")
    expect(text.slideIndexes).toEqual([0])
    expect(text.runs.length).toBeGreaterThan(0)

    // a click on a shape selects it as an element, in view and edit mode; text selection then wins again
    await v.page.locator('.de-slide-frame').first().locator('.de-el[data-top]').first().click()
    const viewed = await lastSelection(v, "c.format === 'pptx' && c.kind === 'element'")
    expect(viewed.slideIndex).toBe(0)
    expect(viewed.elementType).toBeTruthy()

    await v.page.keyboard.press('Escape')
    await v.edit()
    await v.page.locator('.de-slide-frame').first().locator('.de-el[data-top]').first().click()
    const element = await lastSelection(v, "c.format === 'pptx' && c.kind === 'element'")
    expect(element.slideIndex).toBe(0)
    expect(element.elementType).toBeTruthy()

    await selectSlideText(v, 'office-engine')
    const again = await lastSelection(v, "c.format === 'pptx' && c.kind === 'text'")
    expect(again.slideIndexes).toEqual([0])

    await v.page.locator('.de-thumb').nth(1).click()
    await v.page.waitForFunction(() => [...window.__events].reverse().find((e) => e.type === 'selection')?.context === null)
    expect(v.errors).toEqual([])
  })

  test('pptx: a PowerPoint 97 presentation keeps its source format', async () => {
    const v = await viewer({ src: 'samples/sample.ppt' })
    await selectSlideText(v, 'office-engine')
    const c = await lastSelection(v, "c.format === 'pptx' && c.kind === 'text'")
    expect(c.sourceFormat).toBe('ppt')
    expect(v.errors).toEqual([])
  })
})
