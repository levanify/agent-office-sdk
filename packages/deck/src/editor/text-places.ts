import { writtenIn, type Spot, type WrittenText } from '@office/draw/editor'
import type { LaidText } from '../layout/shape-text.ts'
import type { SlidePage } from './page-drawings.ts'

export const nothing = (): WrittenText =>
  writtenIn({
    page: 0,
    layout: { lines: [], width: 0, height: 0, overflow: 0, matrix: undefined, notExact: [] },
    paragraphs: [],
  })
export const escaped = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

export function laidAt(page: SlidePage | undefined, at: string): LaidText | undefined {
  const [, shape] = at.split('/'),
    drawn = page?.spots.find((s) => s.id === shape)?.drawn
  return drawn?.place === at ? drawn.text : drawn?.cells?.find((c) => c.place === at)?.text
}
export const offsetOf = (paragraphs: readonly string[], { block, at }: Spot): number =>
  paragraphs.slice(0, Number(block)).reduce((sum, text) => sum + text.length + 1, 0) + at
export function spotOfOffset(paragraphs: readonly string[], offset: number): Spot {
  let left = offset
  for (const [i, text] of paragraphs.entries()) {
    if (left <= text.length || i === paragraphs.length - 1) return { block: String(i), at: Math.min(left, text.length) }
    left -= text.length + 1
  }
  return { block: '0', at: 0 }
}
