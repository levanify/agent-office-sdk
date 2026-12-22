import { displayed, imageAt, type ImagePosition } from '../model/image-geometry.ts'
import type { ImageReader } from '../model/placed-image.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { rectangle, type FontFace, type Instruction, type Matrix, type PageDrawing, type Media } from '@office/draw'
import { Request, type PageRequest } from '../model/page-request.ts'
import { pieces } from '../model/text-style.ts'
import { advance, baseline, type Story } from '../model/text-box.ts'
import { pageId } from '../model/outline.ts'
import { commands } from '../file/content.ts'
import { dimensions, transform } from '../model/page-space.ts'
import { pageImages } from '../file/images.ts'
import type { Resolve } from '../file/objects.ts'
import type { Sheet } from '../file/page-tree.ts'

export interface Rendition {
  readonly id: string
  readonly matrix: Matrix
  readonly drawing: PageDrawing
  readonly images: readonly ImagePosition[]
  readonly imageAt: (x: number, y: number) => string | undefined
  readonly media: ReadonlyMap<string, Media>
}
function pick(this: Rendition, x: number, y: number) {
  const { width, height } = this.drawing
  return x < 0 || y < 0 || x > width || y > height ? undefined : imageAt(this.images, x, y)
}
function drawStory(story: Story, regular: FontFace | undefined, heavy: FontFace | undefined) {
  const notes = new Set<string>()
  const rows: Instruction[] = []
  for (const [index, line] of pieces(story).entries()) {
    const y = baseline(story, index)
    for (const { column, text, bold, color } of line) {
      if (text === '') continue
      const face = bold ? heavy : regular
      if (face === undefined || face.key.bold !== bold || face.key.italic)
        return refuse('unsupported', 'Supply an upright face with the required weight')
      const glyphs = Array.from(text, (char, from) => ({
        id: face.glyphOf(char.charCodeAt(0)),
        x: story.box.x + advance(story, column + from),
        y,
        advance: advance(story, 1),
        from,
      }))
      if (glyphs.some((glyph) => glyph.id === 0))
        return refuse('unsupported', 'Supply a font with all the required glyphs')
      const weight = bold ? ' Bold' : ''
      notes.add('Showing Courier' + weight + ' with ' + face.key.family + weight + ' at the PDF advances')
      rows.push({ kind: 'glyphs', font: face.key, size: story.size, colour: color, text, glyphs })
    }
  }
  return { rows, notes: [...notes] }
}

export function renderPage(
  pages: readonly Sheet[],
  resolve: Resolve,
  request: PageRequest,
  source: ImageReader,
  face?: FontFace,
  bold?: FontFace,
): Rendition | Refusal {
  const parsed = Request.safeParse(request)
  if (!parsed.success)
    return refuse('invalid', 'Provide a page number, scale up to 16 and a positive region inside the page')
  const { page, scale, region } = parsed.data,
    sheet = pages[page - 1]
  if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
  const { width: w, height: h } = dimensions(sheet),
    area = region ?? { x: 0, y: 0, width: w, height: h }
  const width = area.width * scale,
    height = area.height * scale
  if (
    area.x + area.width > w ||
    area.y + area.height > h ||
    width < 1 ||
    height < 1 ||
    width > 16384 ||
    height > 16384 ||
    width * height > 16777216
  )
    return refuse('invalid', 'Choose a smaller region within the page or adjust the scale')
  const target = pageId(sheet.id),
    story = source.stories.get(target)
  const { image, media } = pageImages(sheet.resources, resolve)
  const preview = story === undefined ? undefined : drawStory(story, face, bold)
  if (isRefusal(preview)) return preview
  const inside = preview?.rows ?? commands(sheet, resolve, image, parsed.data.intent)
  if (isRefusal(inside)) return inside
  const matrix = transform(sheet, scale, area.x, area.y)
  const placement: Matrix = story === undefined ? matrix : [scale, 0, 0, scale, -area.x * scale, -area.y * scale]
  const notExact = preview?.notes ?? []
  const images = [...source.images.values()]
    .filter((picture) => picture.target === target)
    .map((picture) => displayed(sheet, picture, matrix))
  return {
    images,
    imageAt: pick,
    id: sheet.id,
    matrix,
    media,
    drawing: {
      title: `Page ${page}`,
      sourceNumber: page,
      width,
      height,
      notExact,
      instructions: [
        { kind: 'clip', path: rectangle(0, 0, width, height), inside: [{ kind: 'group', matrix: placement, inside }] },
      ],
    },
  }
}
