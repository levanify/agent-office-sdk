import type { Matrix } from '../model/drawing.ts'
import { cosine, degreesTo, sine, tangent } from '../layout/turning.ts'

export const same: Matrix = [1, 0, 0, 1, 0, 0] as const
const far = 9_000_000
export const tidy = (n: number): number => (n > far ? far : n >= -far ? Math.round(n * 1000) / 1000 : -far)
export const chained = ([a, b, c, d, e, f]: Matrix, [g, h, i, j, k, l]: Matrix): Matrix => [a * g + b * i, a * h + b * j, c * g + d * i, c * h + d * j, e * g + f * i + k, e * h + f * j + l]
export const acrossOf = ([a, b]: Matrix): number => Math.sqrt(a * a + b * b)
export const downOf = ([, , c, d]: Matrix): number => Math.sqrt(c * c + d * d)
export const sizeOf = ([a, b, c, d]: Matrix): number => Math.sqrt(Math.abs(a * d - b * c))
export const straight = ([a, b, c, d]: Matrix): boolean => Math.abs(b) < 1e-6 * Math.abs(a) && Math.abs(c) < 1e-6 * Math.abs(d)
export function undone([a, b, c, d, e, f]: Matrix): Matrix | undefined {
  const whole = a * d - b * c
  return whole === 0 ? undefined : [d / whole, -b / whole, -c / whole, a / whole, (c * f - d * e) / whole, (b * e - a * f) / whole]
}
const placed = ([a, b, c, d, e, f]: Matrix, x: number, y: number): string => `${tidy(a * x + c * y + e)} ${tidy(b * x + d * y + f)}`
export function linesPath(matrix: Matrix, points: readonly number[], closed: boolean): string {
  let path = ''
  for (let i = 0; i + 1 < points.length; i += 2) path += `${i === 0 ? 'M' : 'L'}${placed(matrix, points[i] ?? 0, points[i + 1] ?? 0)}`
  return closed && path !== '' ? `${path}Z` : path
}
export function curvesPath(matrix: Matrix, points: readonly number[], closed = false, starts = true): string {
  let path = starts ? `M${placed(matrix, points[0] ?? 0, points[1] ?? 0)}` : ''
  for (let i = starts ? 2 : 0; i + 5 < points.length; i += 6) path += `C${placed(matrix, points[i] ?? 0, points[i + 1] ?? 0)} ${placed(matrix, points[i + 2] ?? 0, points[i + 3] ?? 0)} ${placed(matrix, points[i + 4] ?? 0, points[i + 5] ?? 0)}`
  return closed ? `${path}Z` : path
}
export function boxPath(matrix: Matrix, left: number, top: number, right: number, bottom: number): string {
  const [a, , , d, e, f] = matrix
  if (!straight(matrix)) return linesPath(matrix, [left, top, right, top, right, bottom, left, bottom], true)
  const x1 = tidy(a * left + e), x2 = tidy(a * right + e), y1 = tidy(d * top + f), y2 = tidy(d * bottom + f), x = Math.min(x1, x2), y = Math.min(y1, y2)
  return `M${x} ${y}H${Math.max(x1, x2)}V${Math.max(y1, y2)}H${x}Z`
}
export function arcPoints(x: number, y: number, wide: number, high: number, from: number, sweep: number): readonly number[] {
  const full = Math.min(360, Math.max(-360, sweep)), count = Math.max(1, Math.ceil(Math.abs(full) / 90 - 1e-9)), each = full / count, reach = 4 / 3 * tangent(each / 4), out = [x + wide * cosine(from), y + high * sine(from)]
  for (let i = 0; i < count; i++) {
    const a = from + each * i, b = a + each, cosA = cosine(a), sinA = sine(a), cosB = cosine(b), sinB = sine(b)
    out.push(x + wide * (cosA - reach * sinA), y + high * (sinA + reach * cosA), x + wide * (cosB + reach * sinB), y + high * (sinB - reach * cosB), x + wide * cosB, y + high * sinB)
  }
  return out
}
export function angleOn(x: number, y: number, wide: number, high: number, toX: number, toY: number): number { return degreesTo((toX - x) / Math.max(1e-9, wide), (toY - y) / Math.max(1e-9, high)) }
export function frameOf(path: string): { readonly x: number; readonly y: number; readonly width: number; readonly height: number } {
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity, x = true
  const across = (n: number): void => { left = Math.min(left, n); right = Math.max(right, n) }, down = (n: number): void => { top = Math.min(top, n); bottom = Math.max(bottom, n) }
  for (const [word] of path.matchAll(/[A-Z]|-?[\d.]+(?:e-?\d+)?/g)) {
    if (word >= 'A') { x = word !== 'V'; continue }
    const n = Number(word)
    if (x) across(n); else down(n)
    x = !x
  }
  return left > right || top > bottom ? { x: 0, y: 0, width: 0, height: 0 } : { x: left, y: top, width: right - left, height: bottom - top }
}
