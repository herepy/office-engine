/** PPTX Office Math: read from `a14:m`, drawn as MathML (DOM) / MathJax (SVG), kept whole by a text edit. */
import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { blankPptx } from '../src/core/convert'
import { FontBook } from '../src/core/font/book'
import { mathItems } from '../src/core/draw/math'
import { ommlToMathml } from '../src/core/math/omml-read'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { parseXml } from '../src/core/xml'
import type { SlideModel } from '../src/core/pptx/types'

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

const omml = (inner: string) => `<m:oMath>${inner}</m:oMath>`
const frac = (num: string, den: string) => `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`
const r = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const mathEl = (body: string) => parseXml(`<a14:m xmlns:a14="${A14}" xmlns:m="${M}">${body}</a14:m>`)

describe('OMML → MathML', () => {
  const mathml = (body: string) => ommlToMathml(mathEl(body))

  test('a fraction: C over N', () => {
    const out = mathml(omml(frac(r('C'), r('N'))))
    expect(out.ok).toBe(true)
    expect(out.display).toBe(false)
    expect(out.mathml).toContain('<mfrac><mi>C</mi><mi>N</mi></mfrac>')
    expect(out.mathml).toContain('<math xmlns="http://www.w3.org/1998/Math/MathML">')
  })

  test('a display fraction with sub, sup, radical, delimiter and accent', () => {
    const body = omml(
      `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${r('x')}</m:e></m:rad>` +
        `<m:sSubSup><m:e>${r('a')}</m:e><m:sub>${r('i')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>` +
        `<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e>${r('y')}</m:e></m:d>`,
    )
    const out = mathml(body)
    expect(out.ok).toBe(true)
    expect(out.mathml).toContain('<msqrt><mi>x</mi></msqrt>')
    expect(out.mathml).toContain('<msubsup><mi>a</mi><mi>i</mi><mn>2</mn></msubsup>')
    expect(out.mathml).toContain('<mo>[</mo>')
    expect(out.mathml).toContain('<mo>]</mo>')
  })

  test('a bar, an n-ary operator with limits and a matrix', () => {
    const body = omml(
      `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${r('v')}</m:e></m:bar>` +
        `<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>${r('0')}</m:sub><m:sup>${r('n')}</m:sup><m:e>${r('x')}</m:e></m:nary>` +
        `<m:m><m:mr><m:e>${r('1')}</m:e><m:e>${r('2')}</m:e></m:mr></m:m>`,
    )
    const out = mathml(body)
    expect(out.mathml).toContain('<mover><mi>v</mi><mo stretchy="true">‾</mo></mover>')
    expect(out.mathml).toContain('<munderover><mo>∑</mo><mn>0</mn><mi>n</mi></munderover>')
    expect(out.mathml).toContain('<mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr></mtable>')
  })

  test('an unknown element is taken for its content, a structure with no oMath is not drawn', () => {
    const out = mathml(omml(`<m:foo>${r('x')}</m:foo>`))
    expect(out.ok).toBe(true)
    expect(out.mathml).toContain('<mi>x</mi>')
    expect(out.warnings).toContain('foo')
    const none = ommlToMathml(parseXml(`<a14:m xmlns:m="${M}"/>`))
    expect(none.ok).toBe(false)
    expect(none.mathml).toBeUndefined()
  })
})

// ---------------------------------------------------------------- a deck with formulas

const ns = `xmlns:mc="${MC}" xmlns:a14="${A14}" xmlns:m="${M}"`

function altMath(body: string): string {
  return `<mc:AlternateContent ${ns}><mc:Choice Requires="a14"><a14:m>${body}</a14:m></mc:Choice><mc:Fallback>${r('C/N')}</mc:Fallback></mc:AlternateContent>`
}

function shape(id: number, paras: string): string {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${id * 100000}" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`
  )
}

const INLINE = omml(frac(r('C'), r('N')))
const BLOCK = `<m:oMathPara>${omml(frac(`<m:r><m:t>C</m:t></m:r>${r('+')}${r('c')}${r('N')}`, r('N')))}</m:oMathPara>`

/** blank deck with: shape 21 = text + inline formula + text; shape 22 = one display formula */
async function mathDeck() {
  const zip = await ZipArchive.open(new BlobSource(await blankPptx()))
  const path = 'ppt/slides/slide1.xml'
  const xml = (await zip.text(path))!
  const shapes =
    shape(21, `<a:p><a:r><a:rPr lang="en-US"/><a:t>Cost per </a:t></a:r>${altMath(INLINE)}<a:r><a:rPr lang="en-US"/><a:t> unit</a:t></a:r></a:p>`) +
    shape(22, `<a:p><a:pPr algn="ctr"/>${altMath(BLOCK)}<a:endParaRPr lang="en-US"/></a:p>`)
  return { blob: await rebuildZip(zip, new Map([[path, xml.replace('</p:spTree>', shapes + '</p:spTree>')]])), path }
}

async function partText(blob: Blob, path: string) {
  const zip = await ZipArchive.open(new BlobSource(blob))
  return zip.text(path)
}

async function open() {
  const { blob, path } = await mathDeck()
  const engine = new Engine(() => {})
  await engine.open(blob, {})
  const slide = () => engine.call('pptx.slide', [0]) as Promise<SlideModel>
  return { engine, path, slide, blob }
}

const shapeOf = (m: SlideModel, sid: number) => m.els.find((e): e is Extract<SlideModel['els'][number], { t: 'shape' }> => e.t === 'shape' && e.sid === sid)

describe('pptx formulas: model and editing', () => {
  test('an inline a14:m becomes a math run, a shape holding only one gets blockMath', async () => {
    const { slide } = await open()
    const m = await slide()
    const inline = shapeOf(m, 21)!.text!
    expect(inline.paras[0].runs.map((x) => x.text)).toEqual(['Cost per ', 'C/N', ' unit'])
    const mr = inline.paras[0].runs[1]
    expect(mr.math?.text).toBe('C/N')
    expect(mr.math?.display).toBe(false)
    expect(mr.math?.mathml).toContain('<mfrac>')
    expect(mr.src).toEqual([0, 1])
    const block = shapeOf(m, 22)!.text!
    expect(block.blockMath?.display).toBe(true)
    expect(block.blockMath?.text).toBe('(C+cN)/N')
    expect(block.blockMath?.mathml).toContain('display="block"')
  })

  test('editing the text around a formula keeps it, twice over (the run map follows)', async () => {
    const { engine, slide, path, blob } = await open()
    const original = (await partText(blob, path))!
    const equation = /<a14:m>[\s\S]*?<\/a14:m>/.exec(original)![0]
    const m = await slide()
    const p = shapeOf(m, 21)!.text!.paras[0]
    const spec = (first: string, last: string) => ({
      k: 0,
      runs: [
        { text: first, src: p.runs[0].src },
        { text: '', src: p.runs[1].src, math: true },
        { text: last, src: p.runs[2].src },
      ],
    })
    const after: any = await engine.call('pptx.setText', [0, 21, [spec('Price per', ' item')]])
    const runs = shapeOf(after, 21)!.text!.paras[0].runs
    expect(runs.map((x: any) => x.text)).toEqual(['Price per', 'C/N', ' item'])
    expect(runs[1].math).toBeTruthy()
    // the second edit: the source indices point into the original XML still
    const p2 = shapeOf(after, 21)!.text!.paras[0]
    await engine.call('pptx.setText', [0, 21, [{ k: 0, runs: [
      { text: 'Unit price', src: p2.runs[0].src },
      { text: '', src: p2.runs[1].src, math: true },
      { text: ' each', src: p2.runs[2].src },
    ] }]])
    const xml = (await partText((await engine.call('save', [])) as Blob, path))!
    expect(xml).toContain('Unit price')
    expect(xml).toContain(' each')
    // the equation, and the fallback the alternative content carried, are still there
    expect(xml).toContain(equation)
    expect(xml).toContain('<a14:m>')
    expect(xml).toContain('<m:f>')
    expect(xml).toContain('<m:t>C</m:t>')
    expect(xml).toContain('Requires="a14"')
  })

  test('a formula written directly (no AlternateContent) is read and kept too', async () => {
    const zip = await ZipArchive.open(new BlobSource(await blankPptx()))
    const path = 'ppt/slides/slide1.xml'
    const xml = (await zip.text(path))!
    const direct = `<a14:m ${ns}><m:oMathPara>${omml(frac(r('a'), r('b')))}</m:oMathPara></a14:m>`
    const blob = await rebuildZip(zip, new Map([[path, xml.replace('</p:spTree>', shape(5, `<a:p>${direct}<a:endParaRPr lang="en-US"/></a:p>`) + '</p:spTree>')]]))
    const engine = new Engine(() => {})
    await engine.open(blob, {})
    const m = (await engine.call('pptx.slide', [0])) as SlideModel
    expect(shapeOf(m, 5)!.text?.blockMath?.text).toBe('a/b')
    await engine.call('pptx.setText', [0, 5, [{ k: 0, runs: [{ text: '', src: [0, 0], math: true }] }]])
    expect(await partText((await engine.call('save', [])) as Blob, path)).toContain('<a14:m')
  })

  test('an SVG page of the deck is drawn, formulas included', async () => {
    const { engine } = await open()
    const svg = (await engine.call('pptx.svg', [0])) as string
    expect(svg).toStartWith('<svg')
    expect(svg).toContain('</svg>')
    // the MathJax picture of the display formula: more paths than the two white shape fills
    expect((svg.match(/<path/g) ?? []).length).toBeGreaterThan(3)
  })
})

describe('mathItems (MathJax SVG)', () => {
  const book = new FontBook([], {})
  const math = {
    text: 'C/N',
    display: true,
    key: 'test-fraction',
    mathml: '<math xmlns="http://www.w3.org/1998/Math/MathML" display="block"><mfrac><mi>C</mi><mi>N</mi></mfrac></math>',
  }

  test('a formula becomes drawing commands of the size asked for', async () => {
    const out = await mathItems(math, { sizePx: 24, color: { r: 255, g: 0, b: 0, a: 1 }, fonts: book })
    expect(out).not.toBeNull()
    expect(out!.items.length).toBeGreaterThan(0)
    // a fraction at 24 px: taller than it is wide, around one em across
    expect(out!.w).toBeGreaterThan(20)
    expect(out!.w).toBeLessThan(40)
    expect(out!.h).toBeGreaterThan(40)
    expect(out!.h).toBeLessThan(60)
  })

  test('a formula that could not be read is null, not a broken picture', async () => {
    expect(await mathItems({ ...math, mathml: undefined }, { sizePx: 24, color: { r: 0, g: 0, b: 0, a: 1 }, fonts: book })).toBeNull()
  })
})
