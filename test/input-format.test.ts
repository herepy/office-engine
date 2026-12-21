import { describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert, opInsertRuns } from '../src/react/edit/input'
import { plen, runsText, type RRun, type Sel } from '../src/react/edit/rich'

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const sample = () => Bun.file(S('sample.docx')) as unknown as Blob
const tracked = () => Bun.file(S('tracked.docx')) as unknown as Blob

async function editorOn(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}

async function settle(ed: DocxEditor) {
  for (let i = 0; i < 100 && ed.busy; i++) await Bun.sleep(2)
}

async function savedXml(client: DocumentClient) {
  const out = (await client.call('save')) as Blob
  return (await ZipArchive.open(new BlobSource(out))).text('word/document.xml')
}

/** sample.docx with the title run carrying an explicit rPr like the WorkDesk report */
async function titleDocx() {
  const zip = await ZipArchive.open(new BlobSource(sample()))
  const xml = (await zip.text('word/document.xml'))!.replace(
    '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Quarterly Report</w:t></w:r></w:p>',
    '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="SimHei"/><w:sz w:val="36"/></w:rPr><w:t>Quarterly Report</w:t></w:r></w:p>',
  )
  return rebuildZip(zip, new Map([['word/document.xml', xml]]), DOCX)
}

const paraText = (b: unknown) => runsText((b as Paragraph).runs as RRun[])
const whole = (pa: string, p: Paragraph): Sel => ({ a: { pa, o: 0 }, f: { pa, o: plen(p.runs as RRun[]) } })

describe('replacing a selection keeps the look of the run it starts in', () => {
  test('a whole heading replaced by typed text keeps its run format and saved rPr', async () => {
    const { client, st, ed } = await editorOn(await titleDocx())
    const orig = st.blocks[0] as Paragraph
    const origRun = orig.runs[0] as RRun
    opInsert(ed, whole('0', orig), '2026年第一季度经营分析报告')
    await settle(ed)

    const p = st.blocks[0] as Paragraph
    expect(paraText(p)).toBe('2026年第一季度经营分析报告')
    const run = p.runs[0] as RRun
    expect(run.s).toEqual(origRun.s)
    expect(run.src).toEqual(origRun.src)
    expect(run.d).toEqual(origRun.d)
    expect(run.tc).toBeUndefined()

    const xml = await savedXml(client)
    expect(xml).toContain('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="SimHei"/><w:sz w:val="36"/></w:rPr><w:t xml:space="preserve">2026年第一季度经营分析报告</w:t>')
    client.destroy()
  })

  test('a whole paragraph replaced by several lines keeps that look in every new paragraph', async () => {
    const { client, st, ed } = await editorOn(await titleDocx())
    const orig = st.blocks[0] as Paragraph
    const origRun = orig.runs[0] as RRun
    opInsert(ed, whole('0', orig), 'First line\nSecond line')
    await settle(ed)

    expect([paraText(st.blocks[0]), paraText(st.blocks[1])]).toEqual(['First line', 'Second line'])
    for (const i of [0, 1]) {
      const run = (st.blocks[i] as Paragraph).runs[0] as RRun
      expect(run.s).toEqual(origRun.s)
      expect(run.src).toEqual(origRun.src)
    }
    const xml = await savedXml(client)
    expect(xml.match(/<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="SimHei"\/><w:sz w:val="36"\/><\/w:rPr>/g)).toHaveLength(2)
    client.destroy()
  })

  test('opInsertRuns uses the start run style when replacing a whole paragraph', async () => {
    const { client, st, ed } = await editorOn(sample())
    const pa = String(st.blocks.findIndex((b) => b.t === 'p' && paraText(b).startsWith('1. Highlights')))
    const p = st.blocks[Number(pa)] as Paragraph
    const origRun = p.runs[0] as RRun
    opInsertRuns(ed, whole(pa, p), [[{ t: 'text', text: 'One' }], [{ t: 'text', text: 'Two' }]])
    await settle(ed)

    expect([paraText(st.blocks[2]), paraText(st.blocks[3])]).toEqual(['One', 'Two'])
    for (const i of [2, 3]) {
      const run = (st.blocks[i] as Paragraph).runs[0] as RRun
      expect(run.s).toEqual(origRun.s)
      expect(run.src).toEqual(origRun.src)
    }
    client.destroy()
  })

  test('a cross-run selection takes the style of its start run, not of the text left after it', async () => {
    const { client, st, ed } = await editorOn(sample())
    const p = st.blocks[1] as Paragraph
    const origRun = p.runs[0] as RRun
    const text = paraText(p)
    const end = text.indexOf('large') + 3
    expect(end).toBeGreaterThan(0)
    opInsert(ed, { a: { pa: '1', o: 0 }, f: { pa: '1', o: end } }, 'X')
    await settle(ed)

    const next = st.blocks[1] as Paragraph
    expect(paraText(next)).toBe('X' + text.slice(end))
    const run = next.runs[0] as RRun
    expect(run.text).toBe('X')
    expect(run.s).toEqual(origRun.s)
    expect((run.s as { sz?: number }).sz).toBe(11)
    expect(run.src).toEqual(origRun.src)
    client.destroy()
  })

  test('a selection across paragraphs takes the first paragraph run style', async () => {
    const { client, st, ed } = await editorOn(await titleDocx())
    const title = st.blocks[0] as Paragraph
    const titleRun = title.runs[0] as RRun
    const secondText = paraText(st.blocks[1])
    opInsert(ed, { a: { pa: '0', o: 0 }, f: { pa: '1', o: 6 } }, 'Merged')
    await settle(ed)

    const merged = st.blocks[0] as Paragraph
    expect(paraText(merged)).toBe('Merged' + secondText.slice(6))
    const run = merged.runs[0] as RRun
    expect(run.text).toBe('Merged')
    expect(run.s).toEqual(titleRun.s)
    expect(run.src).toEqual(titleRun.src)
    client.destroy()
  })

  test('pending toolbar formatting wins over the inherited run format', async () => {
    const { client, st, ed } = await editorOn(await titleDocx())
    const orig = st.blocks[0] as Paragraph
    const origRun = orig.runs[0] as RRun
    ed.input.withFormatSelection({ a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }, () =>
      ed.format({ b: true, color: '#ff0000' }, { b: true, color: '#ff0000' }),
    )
    opInsert(ed, whole('0', orig), 'Styled')
    await settle(ed)

    const p = st.blocks[0] as Paragraph
    const run = p.runs[0] as RRun
    expect(run.text).toBe('Styled')
    expect(run.s).toMatchObject({ sz: (origRun.s as { sz?: number }).sz, font: (origRun.s as { font?: string }).font, b: true, color: '#ff0000' })
    expect(ed.pendingStyle()).toBeUndefined()
    client.destroy()
  })

  test('replacing text inside a tracked run does not carry its old tracked change', async () => {
    const { client, st, ed } = await editorOn(tracked())
    const pa = String(st.blocks.findIndex((b) => b.t === 'p' && paraText(b).startsWith('Two new regions launched')))
    const p = st.blocks[Number(pa)] as Paragraph
    const inserted = p.runs[1] as RRun
    expect(inserted.tc).toMatchObject({ k: 'ins' })
    const start = plen([p.runs[0] as RRun]) + 1
    const end = plen(p.runs as RRun[])
    opInsert(ed, { a: { pa, o: start }, f: { pa, o: end } }, 'X')
    await settle(ed)

    const next = st.blocks[Number(pa)] as Paragraph
    const x = (next.runs as RRun[]).find((r) => r.t === 'text' && r.text?.includes('X'))!
    expect(x.s).toEqual(inserted.s)
    expect(x.tc).toBeUndefined()
    client.destroy()
  })

  test('opInsertRuns does not carry the tracked change of the replaced run', async () => {
    const { client, st, ed } = await editorOn(tracked())
    const pa = String(st.blocks.findIndex((b) => b.t === 'p' && paraText(b).startsWith('Two new regions launched')))
    const p = st.blocks[Number(pa)] as Paragraph
    const inserted = p.runs[1] as RRun
    expect(inserted.tc).toMatchObject({ k: 'ins' })
    const start = plen([p.runs[0] as RRun]) + 1
    const end = plen(p.runs as RRun[])
    opInsertRuns(ed, { a: { pa, o: start }, f: { pa, o: end } }, [[{ t: 'text', text: 'X' }], [{ t: 'text', text: 'Y' }]])
    await settle(ed)

    const added = [st.blocks[Number(pa)], st.blocks[Number(pa) + 1]].flatMap((b) =>
      ((b as Paragraph).runs as RRun[]).filter((r): r is RRun & { t: 'text' } => r.t === 'text' && (r.text === 'X' || r.text === 'Y')),
    )
    expect(added.map((r) => r.text)).toEqual(['X', 'Y'])
    for (const run of added) {
      expect(run.s).toEqual(inserted.s)
      expect(run.tc).toBeUndefined()
    }
    client.destroy()
  })
})
