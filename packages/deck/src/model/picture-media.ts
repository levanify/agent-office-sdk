import { Schema } from 'effect'
import { taking, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { pictureKind, uploadedPicture, withoutMetadata } from '@office/draw'
import { child, childrenOf, at, type Element } from '@office/ooxml'
import { placeMedia } from './carry.ts'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { svgUri } from './picture.ts'
import { targetIn } from './relations.ts'
import { vectorArt } from './vector-art.ts'

export const pictureUploads = taking({
  upload: Schema.String.check(Schema.isMinLength(1)).annotate({
    description: 'Bitmap upload ID. SVG needs a matching aspect PNG, ≤4096 px per side.',
  }),
  svg: Schema.optional(
    Schema.String.check(Schema.isMinLength(1)).annotate({
      description: 'Optional static SVG upload ID, ≤1 MiB, 1–4096 px per side. Simple paths, solid shapes, no links.',
    }),
  ),
})
interface PictureMedia {
  readonly changes: readonly DeckChange[]
  readonly width: number
  readonly height: number
  readonly path: string
  readonly svg?: string
}
export function pictureMedia(
  deck: DeckReader,
  context: Pick<Context, 'upload'>,
  input: { readonly upload: string; readonly svg?: string | undefined },
): PictureMedia | Refusal<'invalid'> {
  const picture = uploadedPicture(context, input.upload)
  if (isRefusal(picture)) return picture
  const image = placeMedia(deck, picture.bytes, picture.type)
  if (input.svg === undefined) return { ...image, width: picture.width, height: picture.height }
  const art = vectorArt(context.upload(input.svg))
  if (art === undefined)
    return refuse(
      'invalid',
      'Supply a simple static SVG up to 1 MiB with width and height in pixels from 1 through 4096',
    )
  if (
    picture.type !== 'image/png' ||
    picture.across > 4096 ||
    picture.down > 4096 ||
    picture.across * art.height !== picture.down * art.width ||
    withoutMetadata(picture.bytes) === undefined
  )
    return refuse(
      'invalid',
      'Supply a PNG rendition up to 4096 pixels on either side with the same proportions as the SVG',
    )
  const svg = placeMedia(deck, art.bytes, 'image/svg+xml')
  return {
    path: image.path,
    svg: svg.path,
    changes: [...image.changes, ...svg.changes],
    width: (art.width * 72) / 96,
    height: (art.height * 72) / 96,
  }
}

export type Rendition = 'svg' | 'bitmap' | 'bitmapFallback' | 'unavailable'
export function pictureSource(
  deck: Pick<DeckReader, 'media'>,
  fill: Element | undefined,
): { readonly rendition: Rendition; readonly media: string | undefined } {
  const blip = child(fill, 'a:blip'),
    extension = childrenOf(at(blip, 'a:extLst'), 'a:ext').find((item) => item.attributes['uri'] === svgUri)
  const path = targetIn(child(extension, 'asvg:svgBlip'), 'r:embed')
  const art = path === undefined ? undefined : deck.media(path)
  if (art?.type === 'image/svg+xml' && vectorArt(art.bytes) !== undefined) return { rendition: 'svg', media: path }
  const media = targetIn(blip, 'r:embed')
  const bitmap = media === undefined ? undefined : deck.media(media)
  const kind = bitmap === undefined ? undefined : pictureKind(bitmap.bytes)
  const rendition =
    kind === undefined ? 'unavailable' : kind === 'svg' ? 'svg' : extension === undefined ? 'bitmap' : 'bitmapFallback'
  return { rendition, media }
}
