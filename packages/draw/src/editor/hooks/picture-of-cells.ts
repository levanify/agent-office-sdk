import { Schema } from 'effect'
import { spanOfCopied, type CopiedCells } from './copied-cells.ts'

interface Asker {
  readonly ask: <Reply>(
    action: string,
    input: Readonly<Record<string, unknown>>,
    reply: Schema.Codec<Reply, unknown>,
  ) => Promise<Reply>
  readonly sendFile: (file: {
    readonly name: string
    readonly size: number
    readonly bytes: () => Promise<Uint8Array>
  }) => Promise<string>
}
export interface PictureOfCells {
  readonly upload: string
  readonly width: number
  readonly height: number
}
const Drawn = Schema.Struct({ picture: Schema.String, next: Schema.optional(Schema.String) }),
  margin = 4,
  white = 250

function inkIn({
  data,
  width,
  height,
}: ImageData):
  { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number } | undefined {
  let left = width,
    top = height,
    right = -1,
    bottom = -1
  for (let i = 0; i < data.length; i += 4) {
    if ((data[i + 3] ?? 0) === 0 || Math.min(data[i] ?? 0, data[i + 1] ?? 0, data[i + 2] ?? 0) >= white) continue
    const x = (i / 4) % width,
      y = Math.floor(i / 4 / width)
    left = Math.min(left, x)
    right = Math.max(right, x)
    top = Math.min(top, y)
    bottom = y
  }
  return right < 0
    ? undefined
    : {
        left: Math.max(0, left - margin),
        top: Math.max(0, top - margin),
        right: Math.min(width, right + 1 + margin),
        bottom: Math.min(height, bottom + 1 + margin),
      }
}
async function withoutPaper(
  picture: Uint8Array<ArrayBuffer>,
): Promise<{ readonly blob: Blob; readonly width: number; readonly height: number }> {
  const image = await createImageBitmap(new Blob([picture], { type: 'image/png' })),
    canvas = new OffscreenCanvas(image.width, image.height),
    context = canvas.getContext('2d', { willReadFrequently: true })
  if (context === null) throw new Error('This browser has no room for a canvas')
  context.drawImage(image, 0, 0)
  image.close()
  const { left, top, right, bottom } = inkIn(context.getImageData(0, 0, canvas.width, canvas.height)) ?? {
      left: 0,
      top: 0,
      right: canvas.width,
      bottom: canvas.height,
    },
    width = right - left,
    height = bottom - top,
    kept = context.getImageData(left, top, width, height)
  canvas.width = width
  canvas.height = height
  context.putImageData(kept, 0, 0)
  return { blob: await canvas.convertToBlob({ type: 'image/png' }), width, height }
}
export async function pictureOfCells(host: Asker, from: CopiedCells): Promise<PictureOfCells | undefined> {
  const { picture, next } = await host.ask(
    'fetch',
    { id: from.file, what: 'picture', place: spanOfCopied(from) },
    Drawn,
  )
  if (next !== undefined) return undefined
  const { blob, width, height } = await withoutPaper(Uint8Array.from(atob(picture), (c) => c.charCodeAt(0)))
  return {
    upload: await host.sendFile({
      name: 'cells.png',
      size: blob.size,
      bytes: async () => new Uint8Array(await blob.arrayBuffer()),
    }),
    width,
    height,
  }
}
