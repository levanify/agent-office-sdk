import type { Matrix } from '@office/draw'
import { transform, type PageSpace } from '../model/page-space.ts'

export function toMatrix([a = 1, b = 0, c = 0, d = 1, e = 0, f = 0]: readonly number[]): Matrix {
  return [a, b, c, d, e, f]
}

export function joined([a, b, c, d, e, f]: Matrix, [p, q, r, s, t, u]: Matrix): Matrix {
  return [a * p + b * r, a * q + b * s, c * p + d * r, c * q + d * s, e * p + f * r + t, e * q + f * s + u]
}

export function reversed([a, b, c, d, e, f]: Matrix): Matrix {
  const area = a * d - b * c
  return [d / area, -b / area, -c / area, a / area, (c * f - d * e) / area, (b * e - a * f) / area]
}

export const lengthOf = (x: number, y: number): number => Math.sqrt(x * x + y * y)

export function reachOf(x: number, y: number): number {
  const length = lengthOf(x, y)
  return length === 0 ? 1 : length
}

export const shown = (sheet: PageSpace): Matrix => transform(sheet, 1, 0, 0)

export function bounds(
  [a, b, c, d, e, f]: Matrix,
  corners: { readonly left: number; readonly bottom: number; readonly right: number; readonly top: number },
) {
  const xs: number[] = []
  const ys: number[] = []
  for (const x of [corners.left, corners.right])
    for (const y of [corners.bottom, corners.top]) {
      xs.push(a * x + c * y + e)
      ys.push(b * x + d * y + f)
    }
  const x = Math.min(...xs)
  const y = Math.min(...ys)
  return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y }
}
