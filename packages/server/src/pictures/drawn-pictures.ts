import type { Canvas, Image } from '@napi-rs/canvas'
import { isRefusal, refuse } from '@office/core'
import {
  openAnyPicture,
  withoutMetadata,
  type FontBook,
  type Instruction,
  type OpenedPicture,
  type Pages,
  type PictureTools,
} from '@office/draw'

export interface Drawn {
  readonly bytes: Uint8Array
  readonly notExact: readonly string[]
}
export type Bitmap = Canvas | Image
export type ReadyPicture = OpenedPicture<Bitmap>
export type ReadyPictures = ReadonlyMap<string, ReadyPicture>

const filesInPdf: ReadonlySet<string> = new Set(['image/png', 'image/jpeg'])
const named = (instructions: readonly Instruction[]): readonly string[] =>
  instructions.flatMap((i) =>
    i.kind === 'picture' ? [i.media] : i.kind === 'clip' || i.kind === 'group' ? named(i.inside) : [],
  )
export const mediaIn = (instructions: readonly Instruction[]): ReadonlySet<string> => new Set(named(instructions))

async function pictureTools(): Promise<PictureTools<Bitmap>> {
  const { createCanvas, ImageData, loadImage } = await import('@napi-rs/canvas'),
    copied = (picture: Bitmap, width: number, height: number): Canvas => {
      const canvas = createCanvas(width, height)
      canvas.getContext('2d').drawImage(picture, 0, 0, width, height)
      return canvas
    }
  return {
    decoded: async (bytes, type) => {
      const read = await loadImage(bytes).catch(() => refuse('unsupported', 'This picture cannot be read'))
      if (isRefusal(read) || read.width <= 0 || read.height <= 0) return undefined
      const { width, height } = read
      return { image: filesInPdf.has(type) ? read : copied(read, width, height), width, height }
    },
    fromPixels: ({ data, width, height }) => {
      const canvas = createCanvas(width, height)
      canvas.getContext('2d').putImageData(new ImageData(data, width, height), 0, 0)
      return canvas
    },
    pixelsOf: (image, width, height) => ({
      width,
      height,
      data: new Uint8ClampedArray(copied(image, width, height).getContext('2d').getImageData(0, 0, width, height).data),
    }),
    close: () => undefined,
    words: wordsOf,
  }
}
export const openPicture = async (bytes: Uint8Array, fonts: FontBook): Promise<ReadyPicture | undefined> =>
  openAnyPicture(bytes, await pictureTools(), fonts)
export const wordsOf = (bytes: Uint8Array, encoding: string): string => new TextDecoder(encoding).decode(bytes)
export async function readyPictures(pages: Pages, names: Iterable<string>, fonts: FontBook): Promise<ReadyPictures> {
  const wanted = [...names]
  if (wanted.length === 0) return new Map()
  const tools = await pictureTools(),
    ready = await Promise.all(
      wanted.map(async (name): Promise<readonly [string, ReadyPicture] | undefined> => {
        const media = pages.media(name),
          opened = media === undefined ? undefined : await openAnyPicture(media.bytes, tools, fonts)
        return opened === undefined ? undefined : [name, opened]
      }),
    )
  return new Map(ready.filter((r) => r !== undefined))
}
export function pictureNotes(wanted: Iterable<string>, ready: ReadyPictures): readonly string[] {
  return [
    ...new Set(
      [...wanted].flatMap(
        (name) =>
          ready.get(name)?.notes ?? [
            `The picture ${name.slice(name.lastIndexOf('/') + 1)} cannot be read, and is left out`,
          ],
      ),
    ),
  ]
}
export const inPdfKind = ({ bytes, image }: ReadyPicture): Uint8Array | undefined =>
  (bytes === undefined ? undefined : withoutMetadata(bytes)) ??
  (image !== undefined && 'toBuffer' in image ? image.toBuffer('image/png') : undefined)
