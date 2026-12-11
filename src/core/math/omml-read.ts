/**
 * Office Math (OMML) → MathML, read from the `a14:m` an `mc:Choice` of a PowerPoint slide holds.
 *
 * The file keeps its OMML as it is: this is only what the engine draws (the browser's MathML, MathJax's SVG).
 * The mapping covers the constructs PowerPoint writes most (fractions, scripts, radicals, n-ary operators,
 * delimiters, accents, bars, limits, functions, matrices, equation arrays, boxes, phantoms); an element it does
 * not know is taken for its content, with a warning. A structure it cannot make sense of leaves `ok` false, and
 * the caller shows the linear text.
 */
import { kid, kids, type XEl } from '../xml'
import type { MathRef } from '../pptx/types'
import { ommlText } from './linear'
import { mathmlString, type MNode } from './tex'

export interface OmmlResult {
  /** `<math>` markup; absent when the formula could not be read */
  mathml?: string
  display: boolean
  warnings: string[]
  ok: boolean
}

const el = (t: string, k?: MNode[], a?: Record<string, string>): MNode => ({
  t,
  ...(k && k.length ? { k } : {}),
  ...(a ? { a } : {}),
})
const tok = (t: string, x: string): MNode => ({ t, x })
const attr = (e: XEl | undefined, name: string): string | undefined => kid(e, name)?.a.val

const hide = (pr: XEl | undefined, name: string): boolean => {
  const v = attr(pr, name)
  return v !== undefined && v !== '0' && v !== 'false'
}

const str = (e: XEl | undefined): string => (e ? e.t : '')
const textOfRuns = (e: XEl): string => kids(e, 't').map(str).join('')

const MO = /^[+\-−–—×÷·⋅*=<>≤≥≠≈≡±∓∑∏∫∬∭∮∂∇∞→←↔⇒⇐⇔↦∈∉⊂⊃⊆⊇∪∩∧∨¬∀∃,;:|!()\[\]{}/]+$/
const NUM = /^\d+(?:[.,]\d+)?$/
const LETTER = /^[\p{L}]$/u

/** a run of math: what an `m:r` holds, with the shape its `m:rPr` asks for */
function run(e: XEl): MNode {
  const text = textOfRuns(e)
  if (!text) return el('mrow')
  const pr = kid(e, 'rPr')
  const sty = attr(pr, 'sty')
  const nor = !!kid(pr, 'nor')
  const styled = !!kid(pr, 'scr') // script fonts (fraktur, script): their Unicode letters are in the text already
  if (nor || sty === 'p' || styled) return tok('mtext', text)
  if (NUM.test(text)) return tok('mn', text)
  if (MO.test(text)) return tok('mo', text)
  if (text.length === 1 && LETTER.test(text)) return tok('mi', text)
  if (text.includes(' ')) return tok('mtext', text)
  return tok('mi', text)
}

function children(e: XEl | undefined, warnings: string[]): MNode[] {
  const out: MNode[] = []
  for (const c of e?.c ?? []) out.push(node(c, warnings))
  return out
}

function mrow(k: MNode[]): MNode {
  return k.length === 1 ? k[0] : el('mrow', k)
}

function node(e: XEl, warnings: string[]): MNode {
  switch (e.n) {
    case 'r':
      return run(e)
    case 't':
      return tok('mtext', e.t)
    case 'oMath':
    case 'e':
    case 'num':
    case 'den':
    case 'sub':
    case 'sup':
    case 'deg':
    case 'lim':
    case 'fName':
    case 'oMathPara':
      return mrow(children(e, warnings))
    case 'f': {
      const type = attr(kid(e, 'fPr'), 'type')
      const num = mrow(children(kid(e, 'num'), warnings))
      const den = mrow(children(kid(e, 'den'), warnings))
      return el('mfrac', [num, den], type === 'noBar' ? { linethickness: '0' } : undefined)
    }
    case 'sSup':
    case 'sSub':
    case 'sSubSup': {
      const pr = kid(e, `${e.n}Pr`)
      const base = mrow(children(kid(e, 'e'), warnings))
      const sub = hide(pr, 'subHide') ? undefined : mrow(children(kid(e, 'sub'), warnings))
      const sup = hide(pr, 'supHide') ? undefined : mrow(children(kid(e, 'sup'), warnings))
      if (sub && sup) return el('msubsup', [base, sub, sup])
      if (sub) return el('msub', [base, sub])
      if (sup) return el('msup', [base, sup])
      return base
    }
    case 'sPre': {
      // MathML Core reads mmultiscripts in part: the closest the browser has to a pre-script
      warnings.push('sPre approximated')
      const base = mrow(children(kid(e, 'e'), warnings))
      return el('mmultiscripts', [
        base,
        el('mprescripts'),
        hide(kid(e, 'sPrePr'), 'subHide') ? el('none') : mrow(children(kid(e, 'sub'), warnings)),
        hide(kid(e, 'sPrePr'), 'supHide') ? el('none') : mrow(children(kid(e, 'sup'), warnings)),
      ])
    }
    case 'rad': {
      const pr = kid(e, 'radPr')
      const deg = kid(e, 'deg')
      const body = mrow(children(kid(e, 'e'), warnings))
      if (hide(pr, 'degHide') || !deg || !children(deg, warnings).length) return el('msqrt', [body])
      return el('mroot', [body, mrow(children(deg, warnings))])
    }
    case 'nary': {
      const pr = kid(e, 'naryPr')
      const chr = attr(pr, 'chr') ?? '∫'
      const op = tok('mo', chr)
      const body = mrow(children(kid(e, 'e'), warnings))
      const sub = hide(pr, 'subHide') ? undefined : mrow(children(kid(e, 'sub'), warnings))
      const sup = hide(pr, 'supHide') ? undefined : mrow(children(kid(e, 'sup'), warnings))
      const under = attr(pr, 'limLoc') === 'undOvr'
      if (sub && sup) return el(under ? 'munderover' : 'msubsup', [op, sub, sup])
      if (sub) return el(under ? 'munder' : 'msub', [op, sub])
      if (sup) return el(under ? 'mover' : 'msup', [op, sup])
      return mrow([op, body])
    }
    case 'd': {
      const pr = kid(e, 'dPr')
      const beg = attr(pr, 'begChr') ?? '('
      const end = attr(pr, 'endChr') ?? ')'
      const sep = attr(pr, 'sepChr') ?? '|'
      const parts = kids(e, 'e').map((x) => mrow(children(x, warnings)))
      const inner: MNode[] = []
      parts.forEach((p, i) => {
        if (i) inner.push(tok('mo', sep))
        inner.push(p)
      })
      const open = beg ? [tok('mo', beg)] : []
      const close = end ? [tok('mo', end)] : []
      return el('mrow', [...open, ...inner, ...close])
    }
    case 'acc': {
      const chr = attr(kid(e, 'accPr'), 'chr') ?? '\u0302'
      return el('mover', [mrow(children(kid(e, 'e'), warnings)), tok('mo', chr)], { accent: 'true' })
    }
    case 'bar': {
      const pos = attr(kid(e, 'barPr'), 'pos')
      const line: MNode = { t: 'mo', x: '\u203E', a: { stretchy: 'true' } }
      return el(pos === 'bot' ? 'munder' : 'mover', [mrow(children(kid(e, 'e'), warnings)), line])
    }
    case 'groupChr': {
      const pr = kid(e, 'groupChrPr')
      const pos = attr(pr, 'pos')
      const chr = attr(pr, 'chr') ?? (pos === 'top' ? '\u23DE' : '\u23DF')
      const line = tok('mo', chr)
      return el(pos === 'top' ? 'mover' : 'munder', [mrow(children(kid(e, 'e'), warnings)), line])
    }
    case 'limLow':
      return el('munder', [mrow(children(kid(e, 'e'), warnings)), mrow(children(kid(e, 'lim'), warnings))])
    case 'limUpp':
      return el('mover', [mrow(children(kid(e, 'e'), warnings)), mrow(children(kid(e, 'lim'), warnings))])
    case 'func': {
      const name = mrow(children(kid(e, 'fName'), warnings))
      const arg = mrow(children(kid(e, 'e'), warnings))
      return el('mrow', [name, el('mspace', undefined, { width: '0.1667em' }), arg])
    }
    case 'm': {
      const rows = kids(e, 'mr').map((r) => el('mtr', kids(r, 'e').map((c) => el('mtd', [mrow(children(c, warnings))]))))
      return rows.length ? el('mtable', rows) : el('mrow')
    }
    case 'eqArr': {
      const rows = kids(e, 'e').map((c) => el('mtr', [el('mtd', [mrow(children(c, warnings))])]))
      return rows.length ? el('mtable', rows) : el('mrow')
    }
    case 'box':
    case 'borderBox':
      return el('mrow', children(e, warnings))
    case 'phant': {
      // `m:show` says whether the base is drawn (default yes), unlike the `…Hide` flags
      const show = attr(kid(e, 'phantPr'), 'show')
      if (show === '0' || show === 'false' || show === 'off') return el('none')
      return mrow(children(kid(e, 'e'), warnings))
    }
    default:
      if (e.n.endsWith('Pr')) return el('mrow')
      warnings.push(e.n)
      return el('mrow', children(e, warnings))
  }
}

/** every oMath of an `a14:m` (an oMathPara may hold several, one a line) */
function linesOf(m: XEl): XEl[] {
  if (m.n === 'oMath') return [m]
  const para = m.n === 'oMathPara' ? m : kid(m, 'oMathPara')
  const found = para ? kids(para, 'oMath') : kids(m, 'oMath')
  return found
}

/** the formula of an `a14:m`, as MathML; `ok` false when it cannot be read */
export function ommlToMathml(m: XEl): OmmlResult {
  const warnings: string[] = []
  const lines = linesOf(m)
  const display = m.n === 'oMathPara' || !!kid(m, 'oMathPara')
  if (!lines.length) return { display, warnings: ['no oMath'], ok: false }
  try {
    const body: MNode = lines.length === 1 ? node(lines[0], warnings) : el('mtable', lines.map((l) => el('mtr', [el('mtd', [node(l, warnings)])])))
    return { mathml: mathmlString(el('math', [body], display ? { display: 'block' } : undefined), true), display, warnings, ok: true }
  } catch (e) {
    return { display, warnings: [...warnings, e instanceof Error ? e.message : 'cannot be read'], ok: false }
  }
}

// ---------------------------------------------------------------- model

/** a stable fingerprint of a formula's OMML: the key caches are held by */
export function ommlKey(m: XEl): string {
  let s = ''
  const visit = (e: XEl) => {
    s += e.n
    const names = Object.keys(e.a).sort()
    for (const k of names) s += `\u0001${k}=${e.a[k]}`
    s += `\u0002${e.t}`
    for (const c of e.c) visit(c)
    s += '\u0003'
  }
  visit(m)
  // FNV-1a, 32 bits: short, and a collision only costs a wrong picture, never the file
  let h = 0x811c9dc5
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i)
    h = Math.imul(h, 0x01000193) >>> 0
  }
  return h.toString(16)
}

/** whether an element of a paragraph is the `a14:m` holding an Office Math (XEl names are local: `m`) */
export function isMathEl(e: XEl | undefined): boolean {
  return !!e && e.n === 'm' && (!!kid(e, 'oMath') || !!kid(e, 'oMathPara'))
}

/** the model object of an `a14:m` */
export function mathRefOf(m: XEl): MathRef {
  const r = ommlToMathml(m)
  // `a14:m` has the local name of an OMML matrix: its text is read from the oMath it holds
  const text = linesOf(m).map(ommlText).join(' ')
  return { text, display: r.display, key: ommlKey(m), ...(r.mathml ? { mathml: r.mathml } : {}) }
}
