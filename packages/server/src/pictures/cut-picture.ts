import { Effect } from 'effect'
import { createCanvas, Path2D, type Canvas } from '@napi-rs/canvas'
import { PagePainter, pictureKind, type Cut, type FontBook, type Frame } from '@office/draw'
import { drawing, openPicture, type Bitmap, type ReadyPicture } from './drawn-pictures.ts'

const longest = 4_000,
  drawnAt = 2_000
export function partOf(picture: ReadyPicture, cut: Cut, fonts: FontBook): Canvas | undefined {
  const across = (1 - cut.left - cut.right) * picture.width,
    down = (1 - cut.top - cut.bottom) * picture.height
  if (!(across > 0) || !(down > 0) || cut.left < 0 || cut.top < 0 || cut.right < 0 || cut.bottom < 0) return undefined
  const scale = Math.min(
      picture.image === undefined ? drawnAt / Math.max(across, down) : 1,
      longest / Math.max(across, down),
    ),
    width = Math.max(1, Math.round(across * scale)),
    height = Math.max(1, Math.round(down * scale)),
    canvas = createCanvas(width, height),
    pen = canvas.getContext('2d'),
    frame: Frame = { x: 0, y: 0, width, height }
  if (picture.image !== undefined)
    pen.drawImage(picture.image, cut.left * picture.width, cut.top * picture.height, across, down, 0, 0, width, height)
  else
    new PagePainter<Path2D, Bitmap>({ path: (path) => new Path2D(path), picture: () => picture }, fonts).page(
      pen,
      { title: '', width, height, instructions: [{ kind: 'picture', media: '', frame, crop: cut }], notExact: [] },
      1,
    )
  return canvas
}
export const cutPicture = Effect.fn('cutPicture')(function* (
  bytes: Uint8Array,
  cut: Cut,
  fonts: FontBook,
): Effect.fn.Return<Uint8Array | undefined> {
  const picture = yield* openPicture(bytes, fonts),
    part = picture === undefined ? undefined : partOf(picture, cut, fonts)
  return part === undefined
    ? undefined
    : yield* drawing(() => (pictureKind(bytes) === 'jpeg' ? part.encode('jpeg', 92) : part.encode('png')))
})
export const cutterFor =
  (fonts: FontBook): ((picture: ReadyPicture, cut: Cut) => Uint8Array | undefined) =>
  (picture, cut) => {
    const part = partOf(picture, cut, fonts),
      isPhoto = picture.bytes !== undefined && pictureKind(picture.bytes) === 'jpeg'
    return part === undefined ? undefined : isPhoto ? part.toBuffer('image/jpeg', 92) : part.toBuffer('image/png')
  }
