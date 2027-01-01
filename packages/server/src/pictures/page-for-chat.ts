import { Effect } from 'effect'
import { gzipSync } from 'node:zlib'
import { createCanvas, Path2D, type Canvas } from '@napi-rs/canvas'
import {
  PagePainter,
  pageAsSvg,
  type FontBook,
  type Instruction,
  type PageDrawing,
  type Pages,
  type PictureAsLink,
} from '@office/draw'
import { mediaIn, pictureNotes, readyPictures, type Bitmap, type ReadyPictures } from './drawn-pictures.ts'

export interface DrawnForChat {
  readonly drawing: string
  readonly notExact: readonly string[]
}
export const mostInChat = 100_000
const sharpnesses: readonly number[] = [2, 1.4, 1, 0.7, 0.45, 0.3]
const longest = 2_400,
  quality = 84
const packed = (svg: string): string => gzipSync(svg, { level: 9 }).toString('base64')

function painted(
  { width, height, instructions }: Pick<PageDrawing, 'width' | 'height' | 'instructions'>,
  sharpness: number,
  pictures: ReadyPictures,
  fonts: FontBook,
  paper: string | null,
): string {
  const scale = Math.min(sharpness, longest / Math.max(1, width, height)),
    canvas: Canvas = createCanvas(Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale)))
  new PagePainter<Path2D, Bitmap>(
    { path: (path) => new Path2D(path), picture: (name) => pictures.get(name) },
    fonts,
  ).page(canvas.getContext('2d'), { title: '', width, height, instructions, notExact: [] }, scale, paper)
  return `data:image/webp;base64,${canvas.toBuffer('image/webp', quality).toString('base64')}`
}
const linksAt =
  (sharpness: number, pictures: ReadyPictures, fonts: FontBook): PictureAsLink =>
  (picture) => {
    const { x, y, width, height } = picture.frame,
      own: Instruction = { kind: 'group', matrix: [1, 0, 0, 1, -x, -y], inside: [{ ...picture, opacity: 1 }] }
    return pictures.has(picture.media) && width > 0 && height > 0
      ? painted({ width, height, instructions: [own] }, sharpness, pictures, fonts, null)
      : undefined
  }
export const pageForChat = Effect.fn('pageForChat')(function* (pages: Pages, fonts: FontBook, most = mostInChat) {
  const page = pages.page(0)
  if (page === undefined) return undefined
  const names = mediaIn(page.instructions),
    pictures = yield* readyPictures(pages, names, fonts),
    notExact = [...page.notExact, ...pictureNotes(names, pictures)]
  for (const sharpness of names.size === 0 ? [1] : sharpnesses) {
    const drawing = packed(pageAsSvg(page, fonts, linksAt(sharpness, pictures, fonts)))
    if (drawing.length <= most) return { drawing, notExact }
  }
  for (const sharpness of sharpnesses) {
    const { width, height } = page,
      drawing = packed(
        pageAsSvg(
          { ...page, instructions: [{ kind: 'picture', media: 'whole', frame: { x: 0, y: 0, width, height } }] },
          fonts,
          () => painted(page, sharpness, pictures, fonts, '#FFFFFF'),
        ),
      )
    if (drawing.length <= most || sharpness === sharpnesses.at(-1))
      return {
        drawing,
        notExact: [...notExact, 'This page holds too much for the view in a chat, so its drawing is less sharp'],
      }
  }
  return undefined
})
