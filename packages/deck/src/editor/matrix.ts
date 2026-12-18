import type { Matrix } from '@office/draw'
import type { Point } from './states/dragging.ts'

export const joined = ([a, b, c, d, e, f]: Matrix, [g, h, i, j, k, l]: Matrix): Matrix => [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * l + e, b * k + d * l + f]
export const onMatrix = ([a, b, c, d, e, f]: Matrix, { x, y }: Point): Point => ({ x: a * x + c * y + e, y: b * x + d * y + f })
export function inverted([a, b, c, d, e, f]: Matrix): Matrix {
  const size = a * d - b * c, by = size === 0 ? 1 : size
  return [d / by, -b / by, -c / by, a / by, (c * f - d * e) / by, (b * e - a * f) / by]
}
