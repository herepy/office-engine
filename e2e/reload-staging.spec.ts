import { describe, expect, test } from 'bun:test'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const view = (v: Viewer): Promise<any> => v.page.evaluate(() => window.__ctl.getViewState())
const getFrames = (v: Viewer): Promise<{ frames: any[]; on: boolean }> =>
  v.page.evaluate(() => { const w = window as any; return { frames: w.__stageFrames ?? [], on: w.__stageFramesOn } })

async function startFrames(v: Viewer, selector: string) {
  await v.page.evaluate((selector) => {
    const w = window as any
    w.__stageFrames = []
    w.__stageFramesOn = true
    const tick = () => {
      if (!w.__stageFramesOn) return
      const shown = document.querySelector<HTMLElement>('.de-layer-shown')
      w.__stageFrames.push({
        layers: document.querySelectorAll('.de-layer').length,
        staged: document.querySelectorAll('.de-layer-staged').length,
        nodes: shown?.querySelectorAll(selector).length ?? 0,
        text: shown?.innerText.trim().length ?? 0,
      })
      requestAnimationFrame(tick)
    }
    requestAnimationFrame(tick)
  }, selector)
}

async function waitFrames(v: Viewer, n: number) {
  await v.page.waitForFunction((n) => ((window as any).__stageFrames?.length ?? 0) >= n, n, { timeout: 15_000 })
}

async function waitStaged(v: Viewer) {
  await v.page.waitForFunction(() => ((window as any).__stageFrames ?? []).some((f: { staged: number }) => f.staged > 0), null, { timeout: 15_000 })
}

async function stopFrames(v: Viewer) {
  const frames = await getFrames(v)
  await v.page.evaluate(() => {
    ;(window as any).__stageFramesOn = false
  })
  return frames.frames
}

async function changeWithGate(v: Viewer, src: string, pattern: RegExp, file: string) {
  let release!: () => void
  const gate = new Promise<void>((resolve) => { release = resolve })
  await v.page.route(pattern, async (route) => {
    await gate
    await route.fulfill({ path: `${SAMPLES}/${file}` })
  })
  const loads = (await v.events('load')).length
  await v.page.evaluate((src) => window.__setProps({ src }), src)
  await v.page.waitForFunction(() => window.__ctl.snapshot().loading)
  return {
    release,
    async done() {
      release()
      await v.waitEvent('load', loads + 1)
      await v.page.waitForFunction(() => document.querySelectorAll('.de-layer-staged').length === 0)
      await v.page.waitForTimeout(300)
    },
  }
}

describe('a source change keeps the old view until the new one is laid out', () => {
  test('docx: no empty frame, then the page and offset are restored', async () => {
    const v = await viewer({ src: 'samples/sample.docx', controller: true })
    await v.page.evaluate(() => window.__ctl.gotoPage(3))
    await v.page.waitForTimeout(300)
    await v.page.evaluate(() => {
      document.querySelector<HTMLElement>('.de-scroll')!.scrollTop += 80
    })
    await v.page.waitForTimeout(300)
    const before = await view(v)

    const change = await changeWithGate(v, 'samples/sample.docx?slow', /sample\.docx\?slow/, 'sample.docx')
    await startFrames(v, '.de-page')
    change.release()
    await waitFrames(v, 8)
    await v.waitEvent('load', (await v.events('load')).length)
    await waitStaged(v)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-layer-staged').length === 0)
    const frames = await stopFrames(v)
    await v.page.waitForTimeout(300)

    expect(frames.length).toBeGreaterThan(2)
    expect(frames.some((f) => f.staged > 0)).toBe(true)
    for (const f of frames) {
      expect(f.layers).toBeGreaterThanOrEqual(1)
      expect(f.nodes).toBeGreaterThan(0)
      expect(f.text).toBeGreaterThan(0)
    }
    const after = await view(v)
    expect(after?.kind).toBe('docx')
    expect(after.page).toBe(before.page)
    expect(Math.abs(after.offsetY - before.offsetY)).toBeLessThan(40)
    expect(v.errors).toEqual([])
  })

  test('xlsx: no empty grid, then the row and column are restored', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', controller: true })
    await v.page.evaluate(() => {
      const el = document.querySelector<HTMLElement>('.de-grid')!
      el.scrollTop = 900
      el.scrollLeft = 400
    })
    await v.page.waitForTimeout(300)
    const before = await view(v)

    const change = await changeWithGate(v, 'samples/sample.xlsx?slow', /sample\.xlsx\?slow/, 'sample.xlsx')
    await startFrames(v, '.de-cell')
    change.release()
    await waitFrames(v, 8)
    await v.waitEvent('load', (await v.events('load')).length)
    await waitStaged(v)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-layer-staged').length === 0)
    const frames = await stopFrames(v)
    await v.page.waitForTimeout(300)

    expect(frames.length).toBeGreaterThan(2)
    expect(frames.some((f) => f.staged > 0)).toBe(true)
    for (const f of frames) expect(f.nodes).toBeGreaterThan(0)
    const after = await view(v)
    expect(after?.kind).toBe('xlsx')
    expect(after.sheet).toBe(before.sheet)
    expect(after.row).toBe(before.row)
    expect(after.column).toBe(before.column)
    expect(v.errors).toEqual([])
  })

  test('pdf: the old pages stay until the new first page is drawn, then the page is restored', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: true })
    await v.page.evaluate(() => window.__ctl.gotoPage(3))
    await v.page.waitForTimeout(500)
    const before = await view(v)
    expect(before?.kind).toBe('pdf')

    const change = await changeWithGate(v, 'samples/sample.pdf?slow', /sample\.pdf\?slow/, 'sample.pdf')
    await startFrames(v, '.de-pdf-page')
    change.release()
    await waitFrames(v, 8)
    await v.waitEvent('load', (await v.events('load')).length)
    await waitStaged(v)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-layer-staged').length === 0)
    const frames = await stopFrames(v)
    await v.page.waitForTimeout(300)

    expect(frames.length).toBeGreaterThan(2)
    expect(frames.some((f) => f.staged > 0)).toBe(true)
    for (const f of frames) expect(f.nodes).toBeGreaterThan(0)
    const after = await view(v)
    expect(after?.kind).toBe('pdf')
    expect(after.page).toBe(before.page)
    expect(after.scale).toBeCloseTo(before.scale, 2)
    expect(v.errors).toEqual([])
  })

  test('pptx: no empty slide area, then the slide is restored', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', controller: true })
    await v.page.evaluate(() => window.__ctl.gotoPage(3))
    await v.page.waitForTimeout(300)
    const before = await view(v)

    const change = await changeWithGate(v, 'samples/sample.pptx?slow', /sample\.pptx\?slow/, 'sample.pptx')
    await startFrames(v, '.de-slide-inner')
    change.release()
    await waitFrames(v, 8)
    await v.waitEvent('load', (await v.events('load')).length)
    await waitStaged(v)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-layer-staged').length === 0)
    const frames = await stopFrames(v)
    await v.page.waitForTimeout(300)

    expect(frames.length).toBeGreaterThan(2)
    expect(frames.some((f) => f.staged > 0)).toBe(true)
    for (const f of frames) expect(f.nodes).toBeGreaterThan(0)
    const after = await view(v)
    expect(after?.kind).toBe('pptx')
    expect(after.slide).toBe(before.slide)
    expect(v.errors).toEqual([])
  })
})

describe('rapid and failed source changes', () => {
  test('two source changes in a row leave only the last document', async () => {
    const v = await viewer({ src: 'samples/sample.docx', controller: true })
    const old = await v.page.evaluate(() => window.__clients.map((c) => ({ name: c.name, closed: c.closed })))
    expect(old.length).toBe(1)

    let releaseB!: () => void
    const gateB = new Promise<void>((resolve) => { releaseB = resolve })
    await v.page.route(/sample\.doc\?b/, async (route) => {
      await gateB
      await route.fulfill({ path: `${SAMPLES}/sample.doc` })
    })
    let releaseC!: () => void
    const gateC = new Promise<void>((resolve) => { releaseC = resolve })
    await v.page.route(/sample\.ppt\?c/, async (route) => {
      await gateC
      await route.fulfill({ path: `${SAMPLES}/sample.ppt` })
    })

    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.doc?b' }))
    await v.page.waitForFunction(() => window.__ctl.snapshot().loading)
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.ppt?c' }))
    await v.page.waitForTimeout(100)
    releaseB()
    releaseC()
    await v.page.waitForFunction(() => window.__ctl.snapshot().kind === 'pptx' && !window.__ctl.snapshot().loading)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-layer-staged').length === 0)
    await v.page.waitForTimeout(300)

    const clients = await v.page.evaluate(() => window.__clients.map((c) => ({ name: c.name, closed: c.closed })))
    const docs = clients.filter((c) => c.name === 'sample.doc')
    expect(docs.every((c) => c.closed)).toBe(true)
    expect(clients.some((c) => c.name === 'sample.ppt' && !c.closed)).toBe(true)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-layer').length === 1)
    expect(await v.page.locator('.de-slide-inner').count()).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  })

  test('two PDF source changes in a row leave only the last file', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: true })
    let releaseB!: () => void
    const gateB = new Promise<void>((resolve) => { releaseB = resolve })
    await v.page.route(/sample\.pdf\?pb/, async (route) => {
      await gateB
      await route.fulfill({ path: `${SAMPLES}/sample.pdf` })
    })
    let releaseC!: () => void
    const gateC = new Promise<void>((resolve) => { releaseC = resolve })
    await v.page.route(/sample\.pdf\?pc/, async (route) => {
      await gateC
      await route.fulfill({ path: `${SAMPLES}/sample.pdf` })
    })
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.pdf?pb' }))
    await v.page.waitForFunction(() => window.__ctl.snapshot().loading)
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.pdf?pc' }))
    await v.page.waitForTimeout(100)
    releaseB()
    releaseC()
    await v.page.waitForFunction(() => window.__ctl.snapshot().kind === 'pdf' && !window.__ctl.snapshot().loading)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-layer').length === 1)
    await v.page.waitForTimeout(300)

    const clients = await v.page.evaluate(() => window.__clients.map((c) => c.closed))
    expect(clients.length).toBeGreaterThanOrEqual(2)
    expect(clients.slice(0, -1).every(Boolean)).toBe(true)
    expect(clients.at(-1)).toBe(false)
    expect(await v.page.locator('.de-pdf-page').count()).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  })

  test('a failed new source keeps the old view and reports onError', async () => {
    const v = await viewer({ src: 'samples/sample.docx', controller: true })
    const oldText = await v.pagesText()
    const loads = (await v.events('load')).length
    await v.page.route(/samples\/missing\.docx/, (route) => route.fulfill({ status: 404, body: 'not found' }))
    const errors = (await v.events('error')).length
    await v.page.evaluate(() => window.__setProps({ src: 'samples/missing.docx' }))
    await v.waitEvent('error', errors + 1)
    await v.page.waitForTimeout(500)

    expect(await v.events('load')).toHaveLength(loads)
    expect(await v.pagesText()).toBe(oldText)
    expect(await v.page.locator('.de-error').count()).toBe(0)
    expect(await v.page.locator('.de-layer').count()).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('a failed new PDF keeps the old pages and reports onError', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: true })
    const oldPages = await v.page.locator('.de-pdf-page').count()
    const loads = (await v.events('load')).length
    await v.page.route(/samples\/missing\.pdf/, (route) => route.fulfill({ status: 404, body: 'not found' }))
    const errors = (await v.events('error')).length
    await v.page.evaluate(() => window.__setProps({ src: 'samples/missing.pdf' }))
    await v.waitEvent('error', errors + 1)
    await v.page.waitForTimeout(500)

    expect(await v.events('load')).toHaveLength(loads)
    expect(await v.page.locator('.de-pdf-page').count()).toBe(oldPages)
    expect(await v.page.locator('.de-error').count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('a PDF pdf.js cannot read keeps the old pages and reports onError', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: true })
    const oldPages = await v.page.locator('.de-pdf-page').count()
    await v.page.route(/sample\.pdf\?bad/, (route) => route.fulfill({ contentType: 'application/pdf', body: '%PDF-1.4\nthis file is broken' }))
    const errors = (await v.events('error')).length
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.pdf?bad' }))
    await v.waitEvent('error', errors + 1)
    await v.page.waitForTimeout(500)

    expect(await v.page.locator('.de-pdf-page').count()).toBe(oldPages)
    expect(await v.page.locator('.de-layer').count()).toBe(1)
    expect(await v.page.locator('.de-layer-staged').count()).toBe(0)
    expect(await v.page.locator('.de-error').count()).toBe(0)
    expect(v.errors).toEqual([])
  })
})
