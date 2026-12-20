import { isRefusal, refuse, type Refusal } from '@office/core'
import { rectangle, type Matrix, type PageDrawing, type Media } from '@office/draw'
import { z } from 'zod'
import { commands } from '../file/content.ts'
import { pageImages } from '../file/images.ts'
import type { Resolve } from '../file/objects.ts'
import type { Sheet } from '../file/page-tree.ts'

const Request = z.strictObject({
  page: z.int().positive(), scale: z.number().positive().max(16).default(1),
  region: z.strictObject({ x: z.number().nonnegative(), y: z.number().nonnegative(), width: z.number().positive(), height: z.number().positive() }).optional(),
})
export type PageRequest = z.input<typeof Request>
export interface Rendition { readonly id: string; readonly matrix: Matrix; readonly drawing: PageDrawing; readonly media: ReadonlyMap<string, Media> }
function transform({ angle, left, bottom, right, top }: Sheet, s: number, x: number, y: number): Matrix {
  switch (angle) {
    case 90: return [0, s, s, 0, (-bottom - x) * s, (-left - y) * s]
    case 180: return [-s, 0, 0, s, (right - x) * s, (-bottom - y) * s]
    case 270: return [0, -s, -s, 0, (top - x) * s, (right - y) * s]
    default: return [s, 0, 0, -s, (-left - x) * s, (top - y) * s]
  }
}
export function renderPage(pages: readonly Sheet[], resolve: Resolve, request: PageRequest): Rendition | Refusal {
  const parsed = Request.safeParse(request)
  if (!parsed.success) return refuse('invalid', 'Provide a page number, scale up to 16 and a positive region inside the page')
  const { page, scale, region } = parsed.data, sheet = pages[page - 1]
  if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
  const wide = sheet.right - sheet.left, high = sheet.top - sheet.bottom, sideways = sheet.angle % 180 !== 0
  const w = sideways ? high : wide, h = sideways ? wide : high, area = region ?? { x: 0, y: 0, width: w, height: h }
  const width = area.width * scale, height = area.height * scale
  if (area.x + area.width > w || area.y + area.height > h || width < 1 || height < 1 || width > 16384 || height > 16384 || width * height > 16777216) return refuse('invalid', 'Choose a smaller region within the page or adjust the scale')
  const { image, media } = pageImages(sheet.resources, resolve), inside = commands(sheet, resolve, image)
  if (isRefusal(inside)) return inside
  const matrix = transform(sheet, scale, area.x, area.y)
  return { id: sheet.id, matrix, media, drawing: { title: `Page ${page}`, sourceNumber: page, width, height, notExact: [], instructions: [{ kind: 'clip', path: rectangle(0, 0, width, height), inside: [{ kind: 'group', matrix, inside }] }] } }
}
