import { taking, readAs, refuse, type Refusal } from '@office/core'
import type { Frame, Matrix } from '@office/draw'
import { Result, Schema } from 'effect'
import { dimensions, transform, type PageSpace } from '../model/page-space.ts'

const point = taking({ x: Schema.Finite, y: Schema.Finite })
const location = taking({
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  zoom: Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(16)),
})
const Navigation = Schema.Union([location, taking({ ...location.fields, position: point, anchor: point })])
export type Navigation = typeof Navigation.Type
export interface Viewport {
  readonly id: string
  readonly frame: Frame
  readonly matrix: Matrix
  readonly inverse: Matrix
}

export function navigate(
  pages: readonly (PageSpace & { readonly id: string })[],
  request: Navigation,
): Viewport | Refusal {
  const parsed = readAs(Navigation, request)
  if (Result.isFailure(parsed))
    return refuse('invalid', 'Choose a page, zoom through 16 and either both anchor points or neither')
  const { page, zoom } = parsed.success,
    sheet = pages[page - 1]
  if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
  const { width, height } = dimensions(sheet)
  const [a, b, c, d, e, f] = transform(sheet, zoom, 0, 0)
  let x = 0,
    y = 0
  if ('position' in parsed.success) {
    const { position, anchor } = parsed.success
    if (position.x < sheet.left || position.x > sheet.right || position.y < sheet.bottom || position.y > sheet.top)
      return refuse('invalid', 'Select a point within the cropped page')
    x = anchor.x - (a * position.x + c * position.y + e)
    y = anchor.y - (b * position.x + d * position.y + f)
  }
  const tx = e + x,
    ty = f + y,
    det = a * d - b * c
  const inverse: Matrix = [d / det, -b / det, -c / det, a / det, (c * ty - d * tx) / det, (b * tx - a * ty) / det]
  if (!inverse.every(Number.isFinite)) return refuse('invalid', 'Choose a representable zoom and anchor')
  return {
    id: sheet.id,
    frame: { x, y, width: width * zoom, height: height * zoom },
    matrix: [a, b, c, d, tx, ty],
    inverse,
  }
}
