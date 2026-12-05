import { describe, expect, test } from 'bun:test'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

describe('source change', () => {
  test('the old view stays until the new document is laid out, then the place is restored', async () => {
    const v = await viewer({ src: 'samples/sample.docx', controller: true })
    await v.page.evaluate(() => window.__ctl.gotoPage(3))
    await v.page.waitForTimeout(400)
    const oldText = await v.pagesText()
    const before: any = await v.page.evaluate(() => window.__ctl.getViewState())

    let release!: () => void
    const gate = new Promise<void>((resolve) => { release = resolve })
    await v.page.route(/sample\.docx\?slow/, async (route) => {
      await gate
      await route.fulfill({ path: `${SAMPLES}/sample.docx` })
    })
    const n = (await v.events('load')).length
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.docx?slow' }))
    await v.page.waitForFunction(() => window.__ctl.snapshot().loading)
    // no white screen: the pages of the document shown are still there, with their text
    expect(await v.page.locator('.de-pages').count()).toBe(1)
    expect(await v.pagesText()).toBe(oldText)

    release()
    await v.waitEvent('load', n + 1)
    await v.page.waitForTimeout(500)
    const after: any = await v.page.evaluate(() => window.__ctl.getViewState())
    expect(after?.kind).toBe('docx')
    expect(after!.page).toBe(before!.page)
    expect(v.errors).toEqual([])
  })

  test('preserveViewOnSourceChange: false keeps the old behavior', async () => {
    const v = await viewer({ src: 'samples/sample.docx', preserveView: false })
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.docx?second', preserveViewOnSourceChange: false }))
    await v.page.waitForTimeout(800)
    expect(await v.page.locator('.de-pages').count()).toBe(1)
    expect(v.errors).toEqual([])
  })
})
