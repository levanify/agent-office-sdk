import type { Frame } from '../model/drawing.ts'

export interface Squared<T> {
  readonly block: T
  readonly frame: Frame
}
const sharpest = (short: number, area: number, most: number, least: number): number =>
  Math.max((short * short * most) / (area * area), (area * area) / (short * short * least))
export function squared<T extends { readonly value: number }>(
  blocks: readonly T[],
  room: Frame,
): readonly Squared<T>[] {
  const out: Squared<T>[] = []
  let left = blocks.reduce((sum, b) => sum + b.value, 0),
    { x, y, width, height } = room,
    start = 0
  while (start < blocks.length && width > 0 && height > 0 && left > 0) {
    const scale = (width * height) / left,
      short = Math.min(width, height),
      most = (blocks[start]?.value ?? 0) * scale
    let end = start + 1,
      area = most,
      worst = sharpest(short, area, most, most)
    for (; end < blocks.length; end++) {
      const next = (blocks[end]?.value ?? 0) * scale,
        ratio = sharpest(short, area + next, most, next)
      if (ratio > worst) break
      worst = ratio
      area += next
    }
    const across = width < height,
      deep = area / short
    let along = across ? x : y
    for (const block of blocks.slice(start, end)) {
      const length = (block.value * scale) / deep
      out.push({
        block,
        frame: across ? { x: along, y, width: length, height: deep } : { x, y: along, width: deep, height: length },
      })
      along += length
      left -= block.value
    }
    if (across) {
      y += deep
      height -= deep
    } else {
      x += deep
      width -= deep
    }
    start = end
  }
  return out
}
