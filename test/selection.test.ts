import { describe, expect, test } from 'bun:test'
import { clippedRange, xlsxSelectionCells } from '../src/react/xlsx/selection'
import { MAX_SELECTION_CELLS, MAX_SELECTION_RUNS, MAX_SELECTION_TEXT, selectionRuns, selectionText } from '../src/react/selection'

describe('selection limits', () => {
  test('text is cut to 65,536 characters and says so', () => {
    const short = selectionText('hello')
    expect(short).toEqual({ text: 'hello', truncated: false })
    const long = selectionText('x'.repeat(MAX_SELECTION_TEXT + 10))
    expect(long.text.length).toBe(MAX_SELECTION_TEXT)
    expect(long.truncated).toBe(true)
  })

  test('runs are cut to 1,024 and say so', () => {
    const runs = Array.from({ length: MAX_SELECTION_RUNS + 5 }, (_, i) => i)
    const cut = selectionRuns(runs)
    expect(cut.runs.length).toBe(MAX_SELECTION_RUNS)
    expect(cut.truncated).toBe(true)
  })

  test('a spreadsheet range keeps at most 2,000 cells, top rows first', () => {
    const capped = clippedRange({ r0: 0, c0: 0, r1: 500, c1: 7 }, 500, 8)
    expect(capped.truncated).toBe(true)
    const height = capped.range.r1 - capped.range.r0 + 1
    const width = capped.range.c1 - capped.range.c0 + 1
    expect(height * width).toBeLessThanOrEqual(MAX_SELECTION_CELLS)
    expect(capped.range.c0).toBe(0)
    expect(capped.range.r0).toBe(0)
  })

  test('a whole column is clipped to what the sheet has', () => {
    const capped = clippedRange({ r0: 0, c0: 2, r1: 1_048_575, c1: 2 }, 62, 8)
    expect(capped.range).toEqual({ r0: 0, c0: 2, r1: 61, c1: 2 })
    expect(capped.truncated).toBe(false)
  })

  test('cells carry addresses, values and formulas, blank cells included', () => {
    const cells = xlsxSelectionCells(
      { r0: 0, c0: 0, r1: 1, c1: 1 },
      {
        text: 'Region\tRevenue\nWest\t120',
        sheet: '/xl/worksheets/sheet1.xml',
        range: { r0: 0, c0: 0, r1: 1, c1: 1 },
        cells: [
          [[2, 'Region', 0], [2, 'Revenue', 0]],
          [[2, 'West', 0], [0, 120, 0, 'B2*2']],
        ],
      },
    )
    expect(cells.map((c) => c.address)).toEqual(['A1', 'B1', 'A2', 'B2'])
    expect(cells[0].value).toBe('Region')
    expect(cells[1].value).toBe('Revenue')
    expect(cells[2].value).toBe('West')
    expect(cells[3].value).toBe(120)
    expect(cells[3].formula).toBe('=B2*2')
    expect(cells[3].displayText).toBe('120')
  })
})
