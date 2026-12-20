import type { Matrix } from '@office/draw'

export interface Glyph { readonly left: number; readonly right: number; readonly top: number; readonly bottom: number }
export type Quad = readonly [number, number, number, number, number, number, number, number]

export function quad([a, b, c, d, e, f]: Matrix, { left, top, right, bottom }: Glyph): Quad {
  const point = (x: number, y: number): readonly [number, number] => [a * x + c * y + e, b * x + d * y + f]
  return [...point(left, top), ...point(right, top), ...point(right, bottom), ...point(left, bottom)]
}
