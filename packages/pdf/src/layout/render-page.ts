import { isRefusal, refuse, type Refusal } from '@office/core'
import { rectangle, type FontFace, type Instruction, type Matrix, type PageDrawing, type Media } from '@office/draw'
import { z } from 'zod'
import { advance, baseline, type Stories, type Story } from '../model/text-box.ts'
import { pageId } from '../model/outline.ts'
import { commands } from '../file/content.ts'
import { dimensions, transform } from './navigation.ts'
import { pageImages } from '../file/images.ts'
import type { Resolve } from '../file/objects.ts'
import type { Sheet } from '../file/page-tree.ts'

const Request = z.strictObject({
  intent: z.enum(['view', 'print']).default('view'),
  page: z.int().positive(), scale: z.number().positive().max(16).default(1),
  region: z.strictObject({ x: z.number().nonnegative(), y: z.number().nonnegative(), width: z.number().positive(), height: z.number().positive() }).optional(),
})
export type PageRequest = z.input<typeof Request>
export interface Rendition { readonly id: string; readonly matrix: Matrix; readonly drawing: PageDrawing; readonly media: ReadonlyMap<string, Media> }
function drawStory(story: Story, face: FontFace | undefined): readonly Instruction[] | Refusal {
  if (face === undefined) return refuse('unsupported', 'Supply a font face to draw PDF text')
  const rows: Instruction[] = []
  for (const [index, text] of story.text.split('\n').entries()) {
    const y = baseline(story, index)
    const glyphs = Array.from(text, (char, from) => ({ id: face.glyphOf(char.charCodeAt(0)), x: story.box.x + advance(story, from), y, advance: advance(story, 1), from }))
    if (glyphs.some((glyph) => glyph.id === 0)) return refuse('unsupported', 'Supply a font with all the required glyphs')
    rows.push({ kind: 'glyphs', font: face.key, size: story.size, colour: '#000000', text, glyphs })
  }
  return rows
}

export function renderPage(pages: readonly Sheet[], resolve: Resolve, request: PageRequest, stories: Stories, face?: FontFace): Rendition | Refusal {
  const parsed = Request.safeParse(request)
  if (!parsed.success) return refuse('invalid', 'Provide a page number, scale up to 16 and a positive region inside the page')
  const { page, scale, region } = parsed.data, sheet = pages[page - 1]
  if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
  const { width: w, height: h } = dimensions(sheet), area = region ?? { x: 0, y: 0, width: w, height: h }
  const width = area.width * scale, height = area.height * scale
  if (area.x + area.width > w || area.y + area.height > h || width < 1 || height < 1 || width > 16384 || height > 16384 || width * height > 16777216) return refuse('invalid', 'Choose a smaller region within the page or adjust the scale')
  const story = stories.get(pageId(sheet.id))
  const { image, media } = pageImages(sheet.resources, resolve)
  const inside = story === undefined ? commands(sheet, resolve, image, parsed.data.intent) : drawStory(story, face)
  if (isRefusal(inside)) return inside
  const matrix = transform(sheet, scale, area.x, area.y)
  const placement: Matrix = story === undefined ? matrix : [scale, 0, 0, scale, -area.x * scale, -area.y * scale]
  const notExact = story === undefined || face === undefined ? [] : [`Showing Courier with ${face.key.family} at the PDF advances`]
  return { id: sheet.id, matrix, media, drawing: { title: `Page ${page}`, sourceNumber: page, width, height, notExact, instructions: [{ kind: 'clip', path: rectangle(0, 0, width, height), inside: [{ kind: 'group', matrix: placement, inside }] }] } }
}
