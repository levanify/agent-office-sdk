import { Effect, Schema } from 'effect'
import type { Canvas, Image } from '@napi-rs/canvas'
import {
  mediaIn,
  openAnyPicture,
  openedPictures,
  pictureNotes,
  pictureToolsWith,
  withoutMetadata,
  type FontBook,
  type OpenedPicture,
  type PictureOfPage,
  type Pages,
} from '@office/draw'

export { mediaIn, pictureNotes }
export type Drawn = PictureOfPage
export type Bitmap = Canvas | Image
export type ReadyPicture = OpenedPicture<Bitmap>
export type ReadyPictures = ReadonlyMap<string, ReadyPicture>

class NotDrawn extends Schema.TaggedError<NotDrawn, { readonly brand: unique symbol }>()('NotDrawn', {
  cause: Schema.Defect(),
}) {}
const asked = <T>(ask: () => PromiseLike<T>): Effect.Effect<T, NotDrawn> =>
  Effect.tryPromise({ try: ask, catch: (cause) => new NotDrawn({ cause }) })
export const drawing = <T>(ask: () => PromiseLike<T>): Effect.Effect<T> =>
  Effect.catchTag(asked(ask), 'NotDrawn', ({ cause }) => Effect.die(cause))
export const unlessLacking = <T>(
  ask: () => PromiseLike<T>,
  isLacking: (cause: unknown) => boolean,
): Effect.Effect<T | undefined> =>
  Effect.catchTag(asked(ask), 'NotDrawn', ({ cause }) => (isLacking(cause) ? Effect.undefined : Effect.die(cause)))

const pictureTools = Effect.fn('pictureTools')(function* () {
  return pictureToolsWith({ canvas: yield* drawing(() => import('@napi-rs/canvas')), TextDecoder })
})
export const openPicture = Effect.fn('openPicture')(function* (bytes: Uint8Array, fonts: FontBook) {
  const tools = yield* pictureTools()
  return yield* drawing(() => openAnyPicture(bytes, tools, fonts))
})
export const wordsOf = (bytes: Uint8Array, encoding: string): string => new TextDecoder(encoding).decode(bytes)
export const readyPictures = Effect.fn('readyPictures')(function* (
  pages: Pages,
  names: Iterable<string>,
  fonts: FontBook,
): Effect.fn.Return<ReadyPictures> {
  const wanted = [...names]
  if (wanted.length === 0) return new Map<string, ReadyPicture>()
  const tools = yield* pictureTools()
  return yield* drawing(() => openedPictures(pages, wanted, tools, fonts))
})
export const inPdfKind = ({ bytes, image }: ReadyPicture): Uint8Array | undefined =>
  (bytes === undefined ? undefined : withoutMetadata(bytes)) ??
  (image !== undefined && 'toBuffer' in image ? image.toBuffer('image/png') : undefined)
