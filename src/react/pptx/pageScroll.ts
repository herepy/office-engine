/** Vertical scroll geometry of a PPTX deck: the same pages, padding and gaps the view lays out. */

export function clampPptxPage(page: number, count: number): number {
  if (count <= 0) return 0
  const n = Number.isFinite(page) ? Math.trunc(page) : 0
  return Math.max(0, Math.min(count - 1, n))
}

/** Greatest scrollTop the container can take (0 while the whole deck fits). */
export function pptxMaxScroll(viewportH: number, count: number, slideH: number, pad: number, gap: number): number {
  if (count <= 0) return 0
  return Math.max(0, pad * 2 + count * (slideH + gap) - gap - viewportH)
}

/**
 * The page a resting scroll position reads as: the first/last pages at the ends of the scroll range,
 * the 1/3 reading line between them. A programmatic navigation keeps its requested page separately,
 * for offsets where several requests share one clamped position.
 */
export function pptxPageAtScroll(scrollY: number, viewportH: number, count: number, slideH: number, pad: number, gap: number): number {
  if (count <= 0) return 0
  const max = pptxMaxScroll(viewportH, count, slideH, pad, gap)
  if (max <= 1) return 0
  if (scrollY <= 1) return 0
  if (scrollY >= max - 1) return count - 1
  const pitch = slideH + gap
  return clampPptxPage(Math.floor((scrollY + viewportH / 3 - pad) / pitch), count)
}

/** Where `go(page)` scrolls to: centered when the slide fits the viewport, else at its top padding. */
export function pptxScrollTopForPage(page: number, viewportH: number, count: number, slideH: number, pad: number, gap: number): number {
  if (count <= 0) return 0
  const pitch = slideH + gap
  const target = pad + clampPptxPage(page, count) * pitch - Math.max(0, (viewportH - slideH) / 2)
  return Math.max(0, Math.min(pptxMaxScroll(viewportH, count, slideH, pad, gap), target))
}
