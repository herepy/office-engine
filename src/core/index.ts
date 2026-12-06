import './default-worker'
export * from './source'
export { cssFont, type FontSource } from './fonts'
export * from './font'
export { ZipArchive } from './zip'
export { SaxParser, TreeBuilder, parseXml, parseXmlStream, type XEl, type SaxHandler } from './xml'
export { OpcPackage, type DocKind } from './opc'
export { DocxDocument } from './docx/parser'
export { inlineSpec, paraSpec, tableSpec } from './docx/spec'
export type * from './docx/types'
// Pure table-model operations already used by the editor: exported from core, never copied.
export {
  gridOf,
  rectOf,
  cellsIn,
  insertRow,
  deleteRow,
  insertCol,
  deleteCol,
  mergeCells,
  unmergeCell,
  setBorders,
  patchCells,
  distributeCols,
  newTable,
  tableFromRows,
  gridOf as tableGridOf,
  rectOf as tableRectOf,
  cellsIn as tableCellsIn,
  insertRow as tableInsertRow,
  deleteRow as tableDeleteRow,
  insertCol as tableInsertCol,
  deleteCol as tableDeleteCol,
  mergeCells as tableMergeCells,
  unmergeCell as tableUnmergeCell,
  setBorders as tableSetBorders,
  patchCells as tablePatchCells,
  distributeCols as tableDistributeCols,
  type CellRect,
  type GridCell,
  type BorderPreset,
  type NewPara,
  type CellSeed,
} from '../react/docx/tables'
export { XlsxWorkbook, colName, colIndex } from './xlsx/workbook'
export { formatValue, formatGeneral, serialToDate } from './xlsx/numfmt'
export type * from './xlsx/types'
export { PptxPresentation } from './pptx/parser'
export type * from './pptx/types'
export { Engine } from './worker/engine'
export { DocumentClient, setDefaultWorker, type OpenOptions } from './worker/client'
export type { Events, FileKind, MeasuredText, Methods, OpenResult, PdfExport } from './worker/protocol'
export { writePdf, type PdfOptions } from './pdf/writer'
export { pageToSvg } from './draw/svg'
export { svgItems } from './draw/svg-in'
export { slidePage, type SlideDrawOptions } from './pptx/draw'
export type { Page, DrawItem, Paint, Rgba, Seg, Matrix, StrokeStyle, StdFont, ImageData as DrawImage } from './draw/types'
export { threadsOf, newCommentId, type DocComment, type CommentUser, type CommentMention, type CommentAnchor, type CommentThread } from './comments'
export { highlight, highlightLines, languageOf, languageOfFile, LANGUAGE_NAME, type Token } from './syntax'
