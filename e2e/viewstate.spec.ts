import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const view = (v: Viewer): Promise<any> => v.page.evaluate(() => window.__ctl.getViewState())
const loadCount = async (v: Viewer) => (await v.events('load')).length

/** changes `src` and waits for the next document (the query keeps it a different address) */
async function changeSource(v: Viewer, src: string) {
  const n = await loadCount(v)
  await v.page.evaluate((src) => window.__setProps({ src }), src)
  await v.waitEvent('load', n + 1)
  await v.page.waitForTimeout(500)
}

describe('view state', () => {
  test('docx: the page and offset survive a source change', async () => {
    const v = await viewer({ src: 'samples/sample.docx', controller: true })
    // the third page, 80 px into it (the public gotoPage leaves the page before at the top)
    await v.page.evaluate(() => window.__ctl.gotoPage(3))
    await v.page.waitForTimeout(300)
    await v.page.evaluate(() => {
      document.querySelector<HTMLElement>('.de-scroll')!.scrollTop += 80
    })
    await v.page.waitForTimeout(300)
    const before = await view(v)
    expect(before?.kind).toBe('docx')
    expect(before!.page).toBe(2)

    await changeSource(v, 'samples/sample.docx?second')
    const after = await view(v)
    expect(after?.kind).toBe('docx')
    expect(after!.page).toBe(before!.page)
    expect(Math.abs(after!.offsetY - before!.offsetY)).toBeLessThan(40)
    expect(after!.scale).toBeCloseTo(before!.scale, 2)
    expect(v.errors).toEqual([])
  })

  test('xlsx: the sheet, cell and offset survive a source change in an Excel 97 file', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', controller: true })
    await v.page.evaluate(() => {
      const el = document.querySelector<HTMLElement>('.de-grid')!
      el.scrollTop = 900
      el.scrollLeft = 400
    })
    await v.page.waitForTimeout(300)
    const before = await view(v)
    expect(before?.kind).toBe('xlsx')
    expect(before!.row).toBeGreaterThan(0)
    expect(before!.column).toBeGreaterThan(0)

    await changeSource(v, 'samples/sample.xlsx?second')
    const after = await view(v)
    expect(after?.kind).toBe('xlsx')
    expect(after!.sheet).toBe(before!.sheet)
    expect(after!.row).toBe(before!.row)
    expect(after!.column).toBe(before!.column)
    expect(Math.abs(after!.offsetY - before!.offsetY)).toBeLessThan(40)
    expect(Math.abs(after!.offsetX - before!.offsetX)).toBeLessThan(40)
    expect(v.errors).toEqual([])
  })

  test('pptx: the slide survives a source change in a PowerPoint 97 file', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', controller: true })
    await v.page.evaluate(() => window.__ctl.gotoPage(3))
    await v.page.waitForTimeout(400)
    const before = await view(v)
    expect(before?.kind).toBe('pptx')
    expect(before!.slide).toBeGreaterThan(0)

    await changeSource(v, 'samples/sample.pptx?second')
    const after = await view(v)
    expect(after?.kind).toBe('pptx')
    expect(after!.slide).toBe(before!.slide)
    expect(after!.scale).toBeCloseTo(before!.scale, 2)
    expect(v.errors).toEqual([])
  })

  test('initialViewState: the first document opens where the host says', async () => {
    const v = await viewer({
      src: 'samples/sample.docx',
      controller: true,
      initialViewState: JSON.stringify({ kind: 'docx', page: 2, offsetY: 50, scale: 1 }),
    })
    await v.page.waitForTimeout(500)
    const state = await view(v)
    expect(state?.kind).toBe('docx')
    expect(state.page).toBe(2)
    expect(Math.abs(state.offsetY - 50)).toBeLessThan(40)
    expect(state.scale).toBeCloseTo(1, 2)
    expect((await v.events('viewstate')).length).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  })

  test('initialViewState: a PDF opens at the page the host kept', async () => {
    const v = await viewer({
      src: 'samples/sample.pdf',
      controller: true,
      initialViewState: JSON.stringify({ kind: 'pdf', page: 1, offsetY: 40, scale: 1 }),
    })
    await v.page.waitForTimeout(700)
    const state = await view(v)
    expect(state?.kind).toBe('pdf')
    expect(state.page).toBe(1)
    expect(Math.abs(state.offsetY - 40)).toBeLessThan(50)
    expect(state.scale).toBeCloseTo(1, 2)
    expect(v.errors).toEqual([])
  })

  test('a state of another kind is ignored; a restore does not throw', async () => {
    const v = await viewer({ src: 'samples/sample.docx', controller: true })
    await v.page.evaluate(() => {
      window.__ctl.restoreViewState({ kind: 'pptx', slide: 99, offsetY: 0, scale: 1 })
      window.__ctl.restoreViewState({ kind: 'docx', page: 1, offsetY: 10, scale: 1 })
    })
    await v.page.waitForTimeout(300)
    expect((await view(v))?.kind).toBe('docx')
    expect(v.errors).toEqual([])
  })
})
