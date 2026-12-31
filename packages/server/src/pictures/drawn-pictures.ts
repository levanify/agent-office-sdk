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
  type PictureTools,
} from '@office/draw'

export { mediaIn, pictureNotes }
export type Drawn = PictureOfPage
export type Bitmap = Canvas | Image
export type ReadyPicture = OpenedPicture<Bitmap>
export type ReadyPictures = ReadonlyMap<string, ReadyPicture>

const pictureTools = async (): Promise<PictureTools<Bitmap>> =>
  pictureToolsWith({ canvas: await import('@napi-rs/canvas'), TextDecoder })
export const openPicture = async (bytes: Uint8Array, fonts: FontBook): Promise<ReadyPicture | undefined> =>
  openAnyPicture(bytes, await pictureTools(), fonts)
export const wordsOf = (bytes: Uint8Array, encoding: string): string => new TextDecoder(encoding).decode(bytes)
export async function readyPictures(pages: Pages, names: Iterable<string>, fonts: FontBook): Promise<ReadyPictures> {
  const wanted = [...names]
  return wanted.length === 0 ? new Map() : openedPictures(pages, wanted, await pictureTools(), fonts)
}
export const inPdfKind = ({ bytes, image }: ReadyPicture): Uint8Array | undefined =>
  (bytes === undefined ? undefined : withoutMetadata(bytes)) ??
  (image !== undefined && 'toBuffer' in image ? image.toBuffer('image/png') : undefined)
