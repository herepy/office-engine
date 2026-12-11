/**
 * An Office Math equation of a slide as drawing commands: MathJax lays the MathML out as paths (font cache off, so
 * the picture needs no font), and the SVG reader turns it into the page's own drawing commands.
 *
 * MathJax is loaded the first time a page holds a formula and only then; a build without it, or a formula it cannot
 * read, gives `null` and the caller draws the linear text instead.
 */
import type { FontBook } from '../font/book'
import type { MathRef } from '../pptx/types'
import { svgItems } from './svg-in'
import type { DrawItem, Rgba } from './types'

export interface MathItems {
  items: DrawItem[]
  /** px, at the size asked for */
  w: number
  h: number
}

type Convert = (markup: string, display: boolean) => string

let engine: Promise<Convert | null> | undefined

function load(): Promise<Convert | null> {
  if (!engine) {
    engine = (async () => {
      try {
        const [{ mathjax }, { liteAdaptor }, { RegisterHTMLHandler }, { MathML }, { SVG }] = await Promise.all([
          import('mathjax-full/js/mathjax.js'),
          import('mathjax-full/js/adaptors/liteAdaptor.js'),
          import('mathjax-full/js/handlers/html.js'),
          import('mathjax-full/js/input/mathml.js'),
          import('mathjax-full/js/output/svg.js'),
        ])
        const adaptor = liteAdaptor()
        RegisterHTMLHandler(adaptor)
        const doc = mathjax.document('', {
          InputJax: new MathML(),
          OutputJax: new SVG({ fontCache: 'none' }),
        })
        return (markup, display) => {
          const node = doc.convert(markup, { display }) as Parameters<typeof adaptor.innerHTML>[0]
          return adaptor.innerHTML(node)
        }
      } catch (e) {
        warn(e)
        return null
      }
    })()
  }
  return engine
}

function warn(e: unknown) {
  console.warn('[office-engine] math:', e instanceof Error ? e.message : String(e))
}

const hex = (c: Rgba) => `#${[c.r, c.g, c.b].map((v) => v.toString(16).padStart(2, '0')).join('')}`

/** the `<svg>` of a MathJax container (the assistive MathML beside it is not drawn) */
function svgOf(html: string): string | undefined {
  const at = html.indexOf('<svg')
  const end = html.lastIndexOf('</svg>')
  return at >= 0 && end > at ? html.slice(at, end + 6) : undefined
}

const viewBox = (svg: string): number[] => {
  const m = /viewBox="([^"]+)"/.exec(svg)
  const v = m ? m[1].split(/[\s,]+/).map(Number) : []
  return v.length === 4 && v.every(Number.isFinite) && v[2] > 0 && v[3] > 0 ? v : []
}

const cache = new Map<string, Promise<MathItems | null>>()
const MAX_CACHE = 512

/** `sizePx` is the em size of the text around the formula; `color` what the glyphs are painted */
export function mathItems(math: MathRef, opts: { sizePx: number; color: Rgba; fonts: FontBook; onMissing?: (font: string) => void }): Promise<MathItems | null> {
  if (!math.mathml) return Promise.resolve(null)
  const size = Math.max(1, Math.round(opts.sizePx * 4) / 4)
  const key = `${math.key}|${size}|${hex(opts.color)}`
  let hit = cache.get(key)
  if (hit) return hit
  hit = (async () => {
    const convert = await load()
    if (!convert) return null
    try {
      const markup = convert(math.mathml!, math.display)
      const svg = svgOf(markup)
      if (!svg) return null
      const vb = viewBox(svg)
      if (!vb.length) return null
      const w = (vb[2] / 1000) * size
      const h = (vb[3] / 1000) * size
      const colored = svg.replace(/currentColor/g, hex(opts.color))
      const items = await svgItems(colored, opts.fonts, { width: w, height: h, onMissing: opts.onMissing })
      return { items, w, h }
    } catch (e) {
      warn(e)
      return null
    }
  })()
  cache.set(key, hit)
  if (cache.size > MAX_CACHE) {
    const first = cache.keys().next().value
    if (first !== undefined) cache.delete(first)
  }
  return hit
}
