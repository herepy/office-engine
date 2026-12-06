/**
 * Node verification of the public DOCX programmatic editing API.
 *
 * Runs against the built package (`dist/core.js`) with `worker: false`:
 *   bun run build
 *   node scripts/verify-docx-programmatic.mjs
 */
import { readFileSync } from 'node:fs'
import assert from 'node:assert/strict'
import {
  DocumentClient, inlineSpec, paraSpec, tableDeleteRow, tableInsertRow,
  tableDeleteCol, tableInsertCol, tableMergeCells, tableUnmergeCell,
  tableRectOf, tableSetBorders, tablePatchCells, tableDistributeCols, tableSpec,
} from '../dist/core.js'

const docx = new URL('../playground/public/samples/sample.docx', import.meta.url)

const textOf = (p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')
const blocksOf = (client) => {
  const blocks = []
  let done
  const finished = new Promise((resolve, reject) => {
    done = (e) => (e?.error ? reject(new Error(e.error)) : resolve())
  })
  client.on('docx:blocks', (b) => blocks.push(...b))
  client.on('docx:done', done)
  return { blocks, finished }
}

async function open(bytes, name = 'sample.docx') {
  const client = await DocumentClient.open(new Blob([bytes]), { worker: false, name })
  const state = blocksOf(client)
  await client.call('docx.start')
  await state.finished
  return { client, blocks: state.blocks }
}

const bytes = readFileSync(docx)
const first = await open(bytes)
const p = first.blocks.find((b) => b.t === 'p' && b.pid !== undefined && textOf(b).trim())
assert(p, 'the sample has a paragraph')

// the same conversion through the public entry and through DocumentClient.call
const spec = paraSpec([p])
const called = await first.client.call('docx.paraSpec', [p])
assert(called.pid === spec.pid && called.from === spec.from, 'docx.paraSpec through call')
const run = p.runs.find((r) => r.t === 'text')
assert(run, 'the paragraph has text')
const inline = inlineSpec(run)
const inlineCalled = await first.client.call('docx.inlineSpec', run)
assert(inlineCalled.text === inline.text, 'docx.inlineSpec through call')

// paragraph: text, font size and alignment
const edited = {
  ...spec,
  pristine: false,
  pd: { align: 'center' },
  parts: [[{ text: 'Verified paragraph', set: { sz: 30, color: '#123456' } }]],
}
await first.client.call('docx.edit', { anchor: p.pid, list: [edited] })

// table: one cell's text
const table = first.blocks.find((b) => b.t === 'tbl')
assert(table, 'the sample has a table')
const rowsBefore = table.rows.length
let nextPid = 900000
const mk = (template) => {
  const p = template.blocks.find((b) => b.t === 'p')
  assert(p, 'a table cell has a paragraph')
  return { ...p, pid: nextPid++, from: p.pid, pristine: false, runs: [] }
}
const added = tableInsertRow(table, 0, true, mk)
assert(added.rows.length === rowsBefore + 1, 'tableInsertRow adds a row')
assert(table.rows.length === rowsBefore, 'tableInsertRow does not mutate its input')
const without = tableDeleteRow(added, 1)
assert(without && without.rows.length === rowsBefore, 'tableDeleteRow removes a row')
const rect = tableRectOf(added, [0, 0], [0, 1])
assert(rect, 'tableRectOf finds a rectangle')
assert(tableMergeCells(added, rect), 'tableMergeCells merges two cells')
const merged = tableMergeCells(added, rect)
assert(merged && tableUnmergeCell(merged, 0, 0, mk), 'tableUnmergeCell splits a merged cell')
assert(tableInsertCol(added, 0, true, mk).cols.length === added.cols.length + 1, 'tableInsertCol adds a column')
assert(tableDeleteCol(tableInsertCol(added, 0, true, mk), 1), 'tableDeleteCol removes a column')
assert(tableSetBorders(added, rect, 'outer', '0.5pt solid #000000') !== added, 'tableSetBorders returns a table')
assert(tablePatchCells(added, rect, (c) => ({ ...c, shd: '#ffeeaa' })) !== added, 'tablePatchCells returns a table')
assert(tableDistributeCols(added) !== added, 'tableDistributeCols returns a table')
const tspec = tableSpec(table)
assert(tspec.item !== undefined && tspec.tid === -1, 'an original table is named by item, tid is -1')
const tableCalled = await first.client.call('docx.tableSpec', table)
assert(tableCalled.item === tspec.item && tableCalled.tid === tspec.tid, 'docx.tableSpec through call')
let cell
for (const row of tspec.rows) for (const c of row.cells) if (c.paras.length) cell ??= c
assert(cell, 'the table has a cell')
cell.paras[0] = {
  ...cell.paras[0],
  pristine: false,
  parts: [[{ text: 'Verified cell' }]],
}
await first.client.call('docx.table', { tid: tspec.tid, item: table.item, spec: tspec })

const saved = new Uint8Array(await (await first.client.call('save')).arrayBuffer())
first.client.destroy()

const second = await open(saved)
const paragraph = second.blocks.find((b) => b.t === 'p' && textOf(b) === 'Verified paragraph')
assert(paragraph, 'the saved paragraph is there')
assert(paragraph.ps.align === 'center', 'the paragraph alignment is saved')
assert(paragraph.runs.some((r) => r.t === 'text' && r.text === 'Verified paragraph' && r.s.sz === 30), 'the run size is saved')
const table2 = second.blocks.find((b) => b.t === 'tbl')
assert(table2, 'the saved table is there')
const cellText = table2.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.map((b) => (b.t === 'p' ? textOf(b) : '')))).join('\n')
assert(cellText.includes('Verified cell'), 'the table cell is saved')
second.client.destroy()

console.log('ok: docx paragraph (text, size, alignment)')
console.log('ok: docx table (cell text)')
console.log('ok: docx.paraSpec / docx.tableSpec / docx.inlineSpec through DocumentClient.call (worker:false)')
