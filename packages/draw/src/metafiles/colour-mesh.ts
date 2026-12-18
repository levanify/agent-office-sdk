import type { Instruction, Matrix } from '../model/drawing.ts'
import type { Bytes } from '../pictures/bytes.ts'
import { boxPath, linesPath } from './affine.ts'

interface Corner { readonly x: number; readonly y: number; readonly rgb: readonly [number, number, number] }
const mostCorners = 60_000
const hex = (rgb: readonly number[]): string => `#${rgb.map((n) => Math.min(255, Math.max(0, Math.round(n))).toString(16).padStart(2, '0')).join('').toUpperCase()}`
const middle = (a: Corner, b: Corner): Corner => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2, rgb: [(a.rgb[0] + b.rgb[0]) / 2, (a.rgb[1] + b.rgb[1]) / 2, (a.rgb[2] + b.rgb[2]) / 2] })
function triangle(a: Corner, b: Corner, c: Corner, depth: number, matrix: Matrix, out: Instruction[]): void {
  if (depth === 0) {
    out.push({ kind: 'path', path: linesPath(matrix, [a.x, a.y, b.x, b.y, c.x, c.y], true), fill: { kind: 'solid', colour: hex([0, 1, 2].map((i) => ((a.rgb[i] ?? 0) + (b.rgb[i] ?? 0) + (c.rgb[i] ?? 0)) / 3)) } })
    return
  }
  const ab = middle(a, b), bc = middle(b, c), ca = middle(c, a)
  triangle(a, ab, ca, depth - 1, matrix, out); triangle(ab, b, bc, depth - 1, matrix, out); triangle(ca, bc, c, depth - 1, matrix, out); triangle(ab, bc, ca, depth - 1, matrix, out)
}
export function meshMarks(read: Bytes, matrix: Matrix): readonly Instruction[] {
  const count = Math.min(read.whole32(), mostCorners), shapes = Math.min(read.whole32(), mostCorners), mode = read.whole32(), out: Instruction[] = []
  const corners = Array.from({ length: Math.min(count, Math.ceil(read.left / 16)) }, (): Corner => { const x = read.signed32(), y = read.signed32(), rgb: Corner['rgb'] = [read.whole16() / 256, read.whole16() / 256, read.whole16() / 256]; read.skip(2); return { x, y, rgb } })
  const depth = shapes > 200 ? 1 : 4
  for (let i = 0; i < shapes && read.left >= 8; i++) {
    const a = corners[read.whole32()], b = corners[read.whole32()], c = mode === 2 ? corners[read.whole32()] : undefined
    if (a === undefined || b === undefined) continue
    if (mode === 2) { if (c !== undefined) triangle(a, b, c, depth, matrix, out); continue }
    const along = mode === 0 ? [a.x, a.y, b.x, a.y] : [a.x, a.y, a.x, b.y], spot = (x = 0, y = 0): readonly [number, number] => [matrix[0] * x + matrix[2] * y + matrix[4], matrix[1] * x + matrix[3] * y + matrix[5]]
    out.push({ kind: 'path', path: boxPath(matrix, a.x, a.y, b.x, b.y), fill: { kind: 'linear', from: spot(along[0], along[1]), to: spot(along[2], along[3]), stops: [{ at: 0, colour: hex(a.rgb) }, { at: 1, colour: hex(b.rgb) }] } })
  }
  return out
}
