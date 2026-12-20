import { refuse, type Refusal } from '@office/core'
import type { Frame, Matrix } from '@office/draw'
import { z } from 'zod'
import type { Sheet } from '../file/page-tree.ts'

const point = z.strictObject({ x: z.number(), y: z.number() })
const location = z.strictObject({ page: z.int().positive(), zoom: z.number().positive().max(16) })
const Navigation = z.union([location, location.extend({ position: point, anchor: point })])
export type Navigation = z.infer<typeof Navigation>
export interface Viewport { readonly id: string; readonly frame: Frame; readonly matrix: Matrix; readonly inverse: Matrix }

export function dimensions(sheet: Sheet) {
  const width = (sheet.right - sheet.left) * sheet.unit, height = (sheet.top - sheet.bottom) * sheet.unit
  return sheet.angle % 180 === 0 ? { width, height } : { width: height, height: width }
}
export function transform({ angle, left, bottom, right, top, unit }: Sheet, scale: number, x: number, y: number): Matrix {
  const s = scale * unit
  switch (angle) {
    case 90: return [0, s, s, 0, (-bottom * unit - x) * scale, (-left * unit - y) * scale]
    case 180: return [-s, 0, 0, s, (right * unit - x) * scale, (-bottom * unit - y) * scale]
    case 270: return [0, -s, -s, 0, (top * unit - x) * scale, (right * unit - y) * scale]
    default: return [s, 0, 0, -s, (-left * unit - x) * scale, (top * unit - y) * scale]
  }
}

export function navigate(pages: readonly Sheet[], request: Navigation): Viewport | Refusal {
  const parsed = Navigation.safeParse(request)
  if (!parsed.success) return refuse('invalid', 'Choose a page, zoom through 16 and either both anchor points or neither')
  const { page, zoom } = parsed.data, sheet = pages[page - 1]
  if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
  const { width, height } = dimensions(sheet)
  const [a, b, c, d, e, f] = transform(sheet, zoom, 0, 0)
  let x = 0, y = 0
  if ('position' in parsed.data) {
    const { position, anchor } = parsed.data
    if (position.x < sheet.left || position.x > sheet.right || position.y < sheet.bottom || position.y > sheet.top) return refuse('invalid', 'Select a point within the cropped page')
    x = anchor.x - (a * position.x + c * position.y + e)
    y = anchor.y - (b * position.x + d * position.y + f)
  }
  const tx = e + x, ty = f + y, det = a * d - b * c
  const inverse: Matrix = [d / det, -b / det, -c / det, a / det, (c * ty - d * tx) / det, (b * tx - a * ty) / det]
  if (!inverse.every(Number.isFinite)) return refuse('invalid', 'Choose a representable zoom and anchor')
  return { id: sheet.id, frame: { x, y, width: width * zoom, height: height * zoom }, matrix: [a, b, c, d, tx, ty], inverse }
}
