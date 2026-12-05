import type { LegacyFormat } from '../../core/legacy'
import type { Range, XlsxClip } from '../../core/xlsx/types'
import { colName, T_BOOL, T_NUM } from '../../core/xlsx/workbook'
import { parseTsv } from '../../core/xlsx/clip'
import { MAX_SELECTION_CELLS, type XlsxRangeSelection } from '../selection'

/** the part of a selection a context carries: at most 2000 cells, clipped to what the sheet has */
export function clippedRange(range: Range, rows: number, cols: number): { range: Range; truncated: boolean } {
  const r0 = Math.max(0, range.r0)
  const c0 = Math.max(0, range.c0)
  const r1 = Math.max(r0, Math.min(range.r1, Math.max(0, rows - 1)))
  const c1 = Math.max(c0, Math.min(range.c1, Math.max(0, cols - 1)))
  const width = c1 - c0 + 1
  const height = r1 - r0 + 1
  if (width * height <= MAX_SELECTION_CELLS) return { range: { r0, c0, r1, c1 }, truncated: false }
  // the first cells row by row: a whole column keeps its top, a whole row its left
  const fitRows = Math.max(1, Math.floor(MAX_SELECTION_CELLS / width))
  return { range: { r0, c0, r1: Math.min(r1, r0 + fitRows - 1), c1 }, truncated: true }
}

export function xlsxSelectionBase(input: {
  sheetIndex: number
  sheetName: string
  sourceFormat?: LegacyFormat
  range: Range
  activeCell: { row: number; column: number }
}): XlsxRangeSelection {
  return {
    format: 'xlsx',
    kind: 'range',
    ...(input.sourceFormat ? { sourceFormat: input.sourceFormat } : {}),
    sheetIndex: input.sheetIndex,
    sheetName: input.sheetName,
    range: input.range,
    activeCell: input.activeCell,
    cells: [],
    truncated: false,
  }
}

/** the cells of `capped` from the worker's copied block (its range may start after blank rows / columns) */
export function xlsxSelectionCells(capped: Range, clip: XlsxClip): XlsxRangeSelection['cells'] {
  const byRow = new Map<number, Map<number, NonNullable<XlsxClip['cells'][number][number]>>>()
  clip.cells.forEach((row, i) => {
    const r = clip.range.r0 + i
    const cells = new Map<number, NonNullable<XlsxClip['cells'][number][number]>>()
    row.forEach((cell, j) => {
      if (cell) cells.set(clip.range.c0 + j, cell)
    })
    byRow.set(r, cells)
  })
  // the shown text aligns with the copy's range: a quoted cell may hold tabs and line breaks
  const shown = parseTsv(clip.text)
  const out: XlsxRangeSelection['cells'] = []
  for (let r = capped.r0; r <= capped.r1; r++) {
    for (let c = capped.c0; c <= capped.c1; c++) {
      const cell = byRow.get(r)?.get(c)
      const displayText = shown[r - clip.range.r0]?.[c - clip.range.c0]
      const formula = cell?.[3]
      const raw = cell?.[1]
      const value = cell === undefined ? undefined : cell[0] === T_NUM ? Number(raw) : cell[0] === T_BOOL ? !!raw : raw === '' ? undefined : String(raw)
      out.push({
        row: r,
        column: c,
        address: `${colName(c)}${r + 1}`,
        ...(value !== undefined ? { value } : {}),
        ...(formula !== undefined ? { formula: formula.startsWith('=') ? formula : `=${formula}` } : {}),
        ...(displayText !== undefined ? { displayText } : {}),
      })
    }
  }
  return out
}

