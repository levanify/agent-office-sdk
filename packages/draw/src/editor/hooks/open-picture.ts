import type { FontBook } from '../../fonts/font-book.ts'
import { asked, type Asked } from './page-runner.ts'
import { openAnyPicture, type OpenedPicture, type PictureTools } from '../../paint/opened-picture.ts'

type Bitmap = ImageBitmap | OffscreenCanvas
export type OpenPicture = OpenedPicture<Bitmap>
const sharpest = 2_000
function contextOf(canvas: OffscreenCanvas): OffscreenCanvasRenderingContext2D {
  const context = canvas.getContext('2d')
  if (context === null) throw new Error('This browser has no room for a canvas')
  return context
}
async function decodedArt(blob: Blob): Promise<HTMLImageElement> {
  const address = URL.createObjectURL(blob),
    picture = new Image()
  picture.src = address
  await picture.decode().finally(() => {
    URL.revokeObjectURL(address)
  })
  return picture
}
export function pngRendition(art: Uint8Array): Asked<Uint8Array> {
  return asked(async () => {
    const picture = await decodedArt(new Blob([new Uint8Array(art)], { type: 'image/svg+xml' }))
    const canvas = new OffscreenCanvas(picture.naturalWidth, picture.naturalHeight)
    contextOf(canvas).drawImage(picture, 0, 0)
    const png = await canvas.convertToBlob({ type: 'image/png' })
    return new Uint8Array(await png.arrayBuffer())
  })
}
async function fromLines(
  blob: Blob,
): Promise<{ readonly image: Bitmap; readonly width: number; readonly height: number }> {
  const picture = await decodedArt(blob)
  const width = Math.max(1, picture.naturalWidth),
    height = Math.max(1, picture.naturalHeight),
    larger = Math.max(1, sharpest / Math.max(width, height)),
    canvas = new OffscreenCanvas(Math.ceil(width * larger), Math.ceil(height * larger))
  contextOf(canvas).drawImage(picture, 0, 0, canvas.width, canvas.height)
  return { image: canvas, width: canvas.width, height: canvas.height }
}
const tools = (): PictureTools<Bitmap> => ({
  decoded: async (bytes, type) => {
    const blob = new Blob([new Uint8Array(bytes)], { type })
    if (type === 'image/svg+xml') return fromLines(blob)
    const image = await createImageBitmap(blob)
    return { image, width: image.width, height: image.height }
  },
  fromPixels: ({ data, width, height }) => {
    const canvas = new OffscreenCanvas(width, height)
    contextOf(canvas).putImageData(new ImageData(data, width, height), 0, 0)
    return canvas
  },
  pixelsOf: (image, width, height) => {
    const context = contextOf(new OffscreenCanvas(width, height))
    context.drawImage(image, 0, 0, width, height)
    return { width, height, data: context.getImageData(0, 0, width, height).data }
  },
  close: (image) => {
    if ('close' in image) image.close()
  },
  words: (bytes, encoding) => new TextDecoder(encoding).decode(bytes),
})
export const openPicture = (bytes: Uint8Array, fonts: FontBook): Asked<OpenPicture | undefined> =>
  asked(() => openAnyPicture(bytes, tools(), fonts))
