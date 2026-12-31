import { Result } from 'effect'
import type { FormField } from '../model/form-field.ts'
import { formDrawing } from './form-drawing.ts'
import { watermarkDrawing } from './watermarks.ts'
import { labels, letterWidth } from '../model/page-furniture.ts'
import { geometry } from '../model/drawing-geometry.ts'
import type { Figures } from '../model/page-drawing.ts'
import { markHeight, type Marks } from '../model/markup.ts'
import { imageClip, imageMatrix, displayed, imageAt, type ImagePosition } from '../model/image-geometry.ts'
import type { Picture, ImageReader } from '../model/placed-image.ts'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { rectangle, type FontFace, type Instruction, type Matrix, type PageDrawing, type Media } from '@office/draw'
import { Request, type PageRequest } from '../model/page-request.ts'
import { pieces } from '../model/text-style.ts'
import { advance, baseline, type Story } from '../model/text-box.ts'
import { pageId } from '../model/outline.ts'
import { letters } from '../file/letters.ts'
import { latin } from '../file/objects.ts'
import { commands, contents } from '../file/content.ts'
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

function drawnText(page: Sheet, resolve: Resolve, face: FontFace) {
  const stream = contents(page, resolve)
  if (isRefusal(stream)) return stream
  if (face.key.bold || face.key.italic) return refuse('unsupported', 'Supply an upright PDF text face')
  const lines = letters(page, resolve, latin(stream), 100000)
  if (isRefusal(lines)) return lines
  const inside: Instruction[] = []
  const notes = new Set<string>()
  for (const { text, glyphs } of lines) {
    for (const [i, glyph] of glyphs.entries()) {
      const { size, font, baseline, ink, left } = glyph
      if (font !== '/Courier' && font !== '/Helvetica')
        return refuse('unsupported', 'This PDF font needs a matching face')
      const id = face.glyphOf(text.charCodeAt(i))
      if (id === 0) return refuse('unsupported', 'Supply a font with the requested glyphs')
      notes.add('Showing ' + font.slice(1) + ' with ' + face.key.family + ' at the PDF advances')
      inside.push({
        kind: 'glyphs',
        font: face.key,
        size,
        colour: ink,
        text: text.charAt(i),
        glyphs: [{ id, x: left, y: -baseline, advance: glyph.right - left, from: 0 }],
      })
    }
  }
  if (inside.length === 0) return refuse('unsupported', 'This page has no drawable text')
  const rows: Instruction[] = [{ kind: 'group', matrix: [1, 0, 0, -1, 0, 0], inside }]
  return { rows, notes: [...notes] }
}

function storyPlacement({ left, top }: Sheet, [a, b, c, d, e, f]: Matrix): Matrix {
  return [a, b, c === 0 ? 0 : -c, d === 0 ? 0 : -d, a * left + c * top + e, b * left + d * top + f]
}
function pictureCommands(sheet: Sheet, pictures: readonly Picture[], image: ReturnType<typeof pageImages>['image']) {
  const rows: Instruction[] = []
  for (const picture of pictures) {
    const source = image('/' + picture.id)
    if (isRefusal(source)) return source
    const clip = imageClip(picture)
    rows.push({
      kind: 'group',
      matrix: imageMatrix(sheet, picture),
      inside: [
        clip === undefined
          ? source
          : {
              kind: 'clip',
              path: rectangle(clip.x, 1 - clip.y - clip.height, clip.width, clip.height),
              inside: [source],
            },
      ],
    })
  }
  return rows
}
export function renderPage(
  pages: readonly Sheet[],
  resolve: Resolve,
  request: PageRequest,
  source: ImageReader & { readonly marks?: Marks; readonly figures?: Figures; readonly fields?: readonly FormField[] },
  face?: FontFace,
  bold?: FontFace,
): Rendition | Refusal {
  const parsed = readAs(Request, request)
  if (Result.isFailure(parsed))
    return refuse('invalid', 'Provide a page number, scale up to 16 and a positive region inside the page')
  const { page, scale, region } = parsed.success,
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
  const media = new Map<string, Media>()
  const { image } = pageImages(sheet.resources, resolve, media)
  const pictures = [...source.images.values()].filter((picture) => picture.target === target)
  const artwork =
    story !== undefined
      ? undefined
      : pictures.length > 0
        ? pictureCommands(sheet, pictures, image)
        : commands(sheet, resolve, image, parsed.success.intent)
  const preview =
    story === undefined
      ? isRefusal(artwork) && face !== undefined
        ? drawnText(sheet, resolve, face)
        : undefined
      : drawStory(story, face, bold)
  if (isRefusal(preview)) return preview
  const inside = preview?.rows ?? artwork
  if (inside === undefined) throw Error('Missing PDF page drawing')
  if (isRefusal(inside)) return inside
  const matrix = transform(sheet, scale, area.x, area.y)
  const placement = story === undefined ? matrix : storyPlacement(sheet, matrix)
  const notExact = preview?.notes ?? []
  const layers: Instruction[] = [{ kind: 'group', matrix: placement, inside }]
  if (sheet.running !== undefined || sheet.bates !== undefined) {
    if (face === undefined || face.key.bold || face.key.italic)
      return refuse('unsupported', 'Supply a regular PDF font for running text')
    const rows: Instruction[] = []
    for (const { text, x, y } of labels(sheet)) {
      const glyphs = Array.from(text, (char, from) => ({
        id: face.glyphOf(char.charCodeAt(0)),
        x: x + from * letterWidth,
        y,
        advance: letterWidth,
        from,
      }))
      if (glyphs.some((g) => g.id === 0)) return refuse('unsupported', 'Supply the glyphs for the running text')
      rows.push({ kind: 'glyphs', font: face.key, size: 9, colour: '#000000', text, glyphs })
    }
    layers.push({ kind: 'group', matrix: [scale, 0, 0, scale, -area.x * scale, -area.y * scale], inside: rows })
  }
  for (const stamp of sheet.watermarks ?? []) {
    const layer = watermarkDrawing(sheet, stamp, source, face)
    if (isRefusal(layer)) return layer
    for (const [key, value] of layer.media) media.set(key, value)
    const group: Instruction = {
      kind: 'group',
      matrix: [scale, 0, 0, scale, -area.x * scale, -area.y * scale],
      inside: [layer.item],
    }
    if (stamp.layer === 'background') layers.unshift(group)
    else layers.push(group)
  }
  const annotations: Instruction[] = []
  for (const { mark, glyphs } of source.marks?.values() ?? []) {
    if (mark.target !== target) continue
    const colour = mark.color
    if (mark.kind === 'highlight')
      annotations.push({
        kind: 'path',
        fill: { kind: 'solid', colour, opacity: 0.35 },
        path: glyphs.map((g) => rectangle(g.left, g.bottom, g.right - g.left, g.top - g.bottom)).join(' '),
      })
    else
      annotations.push({
        kind: 'path',
        stroke: { colour, width: (mark.thickness ?? 1) / sheet.unit },
        path: glyphs
          .map((g) => 'M' + g.left + ' ' + markHeight(mark, g) + ' L' + g.right + ' ' + markHeight(mark, g))
          .join(' '),
      })
  }
  for (const { figure } of source.figures?.values() ?? []) {
    if (figure.target !== target) continue
    const { lines, color } = geometry(figure)
    for (const { from, to, width } of lines)
      annotations.push({
        kind: 'path',
        stroke: { colour: color, width },
        path: 'M' + from.x + ' ' + from.y + ' L' + to.x + ' ' + to.y,
      })
  }
  const widgets = formDrawing(source.fields ?? [], page, face)
  if (isRefusal(widgets)) return widgets
  annotations.push(...widgets)
  if (annotations.length > 0) layers.push({ kind: 'group', matrix, inside: annotations })
  const images = pictures.map((picture) => displayed(sheet, picture, matrix))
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
      instructions: [{ kind: 'clip', path: rectangle(0, 0, width, height), inside: layers }],
    },
  }
}
