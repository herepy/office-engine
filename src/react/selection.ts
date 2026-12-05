/**
 * What a host needs of the selection and of the view, without reading the viewer's DOM or React state.
 * A file converted from another format (Word 97-2003, RTF, OpenDocument…) keeps the kind it opens as;
 * `sourceFormat` says which file it was.
 */
import type { LegacyFormat } from '../core/legacy'

/** the text a selection context carries at most (characters) */
export const MAX_SELECTION_TEXT = 65_536
/** the runs a text selection context carries at most */
export const MAX_SELECTION_RUNS = 1_024
/** the cells a spreadsheet selection context carries at most */
export const MAX_SELECTION_CELLS = 2_000

export type SelectionContext =
  | DocxTextSelection
  | XlsxRangeSelection
  | PptxTextSelection
  | PptxElementSelection

export interface SelectionRun {
  runIndex: number
  paragraphId?: string
  pageIndex: number
}

export interface PptxSelectionRun {
  runIndex: number
  slideIndex: number
  shapeId?: string
}

export interface DocxTextSelection {
  format: 'docx'
  kind: 'text'
  /** the file it was converted from, when it is not OOXML (.doc, .rtf, .odt…) */
  sourceFormat?: LegacyFormat
  text: string
  /** 0 based */
  pageIndexes: number[]
  paragraphIds: string[]
  runs: SelectionRun[]
  truncated: boolean
  truncationReasons: Array<'text' | 'runs'>
}

export interface XlsxRangeSelection {
  format: 'xlsx'
  kind: 'range'
  /** the file it was converted from, when it is not OOXML (.xls, .ods…) */
  sourceFormat?: LegacyFormat
  /** 0 based */
  sheetIndex: number
  sheetName: string
  /** 0 based, after merged cells are taken in */
  range: { r0: number; c0: number; r1: number; c1: number }
  /** 0 based */
  activeCell: { row: number; column: number }
  cells: Array<{
    row: number
    column: number
    /** "B3" */
    address: string
    value?: unknown
    formula?: string
    displayText?: string
  }>
  truncated: boolean
}

export interface PptxTextSelection {
  format: 'pptx'
  kind: 'text'
  /** the file it was converted from, when it is not OOXML (.ppt, .odp…) */
  sourceFormat?: LegacyFormat
  text: string
  /** 0 based */
  slideIndexes: number[]
  shapeIds: string[]
  runs: PptxSelectionRun[]
  truncated: boolean
}

export interface PptxElementSelection {
  format: 'pptx'
  kind: 'element'
  /** the file it was converted from, when it is not OOXML (.ppt, .odp…) */
  sourceFormat?: LegacyFormat
  /** 0 based */
  slideIndex: number
  elementIndex: number
  elementType: string
  shapeId?: string
  name?: string
  text?: string
  bounds?: { x: number; y: number; width: number; height: number }
  truncated: boolean
}

/** The place a viewer shows, to put it back after the file is opened again. */
export type ViewState =
  | {
      kind: 'docx'
      /** 0 based, the page at the top of the view */
      page: number
      /** CSS pixels below the top of that page */
      offsetY: number
      scale: number
    }
  | {
      kind: 'pptx'
      /** 0 based */
      slide: number
      offsetY: number
      scale: number
    }
  | {
      kind: 'pdf'
      /** 0 based, the page at the top of the view */
      page: number
      offsetY: number
      scale: number
    }
  | {
      kind: 'xlsx'
      /** 0 based */
      sheet: number
      /** 0 based, the first cell of the scrolling part of the view */
      row: number
      /** 0 based */
      column: number
      /** CSS pixels into that cell */
      offsetX: number
      offsetY: number
    }

/** the text of a selection, cut to what a context carries; `truncated` says it was */
export function selectionText(text: string): { text: string; truncated: boolean } {
  if (text.length <= MAX_SELECTION_TEXT) return { text, truncated: false }
  return { text: text.slice(0, MAX_SELECTION_TEXT), truncated: true }
}

/** the runs of a selection, cut to what a context carries; `truncated` says it was */
export function selectionRuns<T>(runs: T[]): { runs: T[]; truncated: boolean } {
  if (runs.length <= MAX_SELECTION_RUNS) return { runs, truncated: false }
  return { runs: runs.slice(0, MAX_SELECTION_RUNS), truncated: true }
}
