import { createCanvas, loadImage, type Image } from '@napi-rs/canvas'
import { isRefusal, refuse } from '@office/core'
import type { Instruction, Media, Pages } from '@office/draw'

export interface Drawn { readonly bytes: Uint8Array; readonly notExact: readonly string[] }
export interface ReadyPicture { readonly picture: Image; readonly width: number; readonly height: number; readonly media: Media }
export type ReadyPictures = ReadonlyMap<string, ReadyPicture>

const named = (instructions: readonly Instruction[]): readonly string[] => instructions.flatMap((i) => (i.kind === 'picture' ? [i.media] : i.kind === 'clip' || i.kind === 'group' ? named(i.inside) : []))
export const mediaIn = (instructions: readonly Instruction[]): ReadonlySet<string> => new Set(named(instructions))

export async function readyPictures(pages: Pages, names: Iterable<string>): Promise<ReadyPictures> {
  const ready = await Promise.all([...names].map(async (name): Promise<readonly [string, ReadyPicture] | undefined> => {
    const media = pages.media(name)
    if (media === undefined) return undefined
    const picture = await loadImage(media.bytes).catch(() => refuse('unsupported', 'This picture cannot be read'))
    return isRefusal(picture) || picture.width <= 0 || picture.height <= 0 ? undefined : [name, { picture, width: picture.width, height: picture.height, media }]
  }))
  return new Map(ready.filter((r) => r !== undefined))
}
export const unreadable = (wanted: Iterable<string>, ready: ReadyPictures): readonly string[] => [...wanted].filter((name) => !ready.has(name)).map((name) => `The picture ${name.slice(name.lastIndexOf('/') + 1)} cannot be read, and is left out`)
export function inPdfKind({ picture, width, height, media }: ReadyPicture): Uint8Array {
  const [a, b] = media.bytes
  if ((a === 0xff && b === 0xd8) || (a === 0x89 && b === 0x50)) return media.bytes
  const canvas = createCanvas(width, height)
  canvas.getContext('2d').drawImage(picture, 0, 0, width, height)
  return canvas.toBuffer('image/png')
}
