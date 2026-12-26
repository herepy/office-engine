import { describe, expect, test } from 'bun:test'
import { clampPptxPage, pptxMaxScroll, pptxPageAtScroll, pptxScrollTopForPage } from '../src/react/pptx/pageScroll'

const PAD = 24
const GAP = 24

describe('pptx page scroll mapping', () => {
  test('the last page reads at the bottom in a narrow, tall viewport', () => {
    // 4 slides, 264px high after scaling, in a 600px viewport: the old 1/3-line formula read the bottom as page 3
    const page = (y: number) => pptxPageAtScroll(y, 600, 4, 264, PAD, GAP)
    const max = pptxMaxScroll(600, 4, 264, PAD, GAP)
    expect(max).toBe(576)
    expect(page(0)).toBe(0)
    expect(page(max)).toBe(3)
    for (let i = 0; i < 4; i++) {
      const y = pptxScrollTopForPage(i, 600, 4, 264, PAD, GAP)
      expect(page(y)).toBe(i)
    }
  })

  test('top and bottom map to the first and last pages for every ratio, and the result is monotonic', () => {
    for (const count of [1, 3, 4, 5, 10]) {
      for (const viewportH of [40, 200, 600, 1200, 2400]) {
        for (const slideH of [10, 72, 170, 264, 600, 1200]) {
          const max = pptxMaxScroll(viewportH, count, slideH, PAD, GAP)
          expect(pptxPageAtScroll(0, viewportH, count, slideH, PAD, GAP)).toBe(0)
          let was = 0
          const steps = 20
          for (let k = 0; k <= steps; k++) {
            const y = (max * k) / steps
            const page = pptxPageAtScroll(y, viewportH, count, slideH, PAD, GAP)
            expect(page).toBeGreaterThanOrEqual(0)
            expect(page).toBeLessThanOrEqual(count - 1)
            expect(page).toBeGreaterThanOrEqual(was)
            was = page
          }
          if (max > 1) expect(pptxPageAtScroll(max, viewportH, count, slideH, PAD, GAP)).toBe(count - 1)
        }
      }
    }
  })

  test('navigation targets stay within the scroll range and reach every page where positions are distinct', () => {
    for (const count of [3, 4, 5]) {
      for (const viewportH of [600, 900]) {
        for (const slideH of [140, 264, 330, 500]) {
          const max = pptxMaxScroll(viewportH, count, slideH, PAD, GAP)
          for (let i = 0; i < count; i++) {
            expect(clampPptxPage(i, count)).toBe(i)
            const y = pptxScrollTopForPage(i, viewportH, count, slideH, PAD, GAP)
            expect(y).toBeGreaterThanOrEqual(0)
            expect(y).toBeLessThanOrEqual(max)
            // while the centered slide is at the 1/3 reading line, scrolling alone reads the requested page
            if (i > 0 && i < count - 1 && slideH * 3 >= viewportH && y > 1 && y < max - 1) expect(pptxPageAtScroll(y, viewportH, count, slideH, PAD, GAP)).toBe(i)
          }
        }
      }
    }
  })

  test('page indices are clamped or defaulted for invalid input', () => {
    expect(clampPptxPage(-2, 4)).toBe(0)
    expect(clampPptxPage(9, 4)).toBe(3)
    expect(clampPptxPage(Number.NaN, 4)).toBe(0)
    expect(clampPptxPage(2, 0)).toBe(0)
    expect(pptxPageAtScroll(100, 600, 0, 264, PAD, GAP)).toBe(0)
    expect(pptxScrollTopForPage(9, 600, 0, 264, PAD, GAP)).toBe(0)
  })
})
