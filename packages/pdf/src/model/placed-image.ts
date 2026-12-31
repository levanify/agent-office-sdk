import { taking, Amount, lastingId, lastingText, record } from '@office/core'
import { base64, fromBase64 } from '@office/draw'
import { Schema } from 'effect'
import { withinCrop } from './image-geometry.ts'
import { jpegSize } from './jpeg.ts'
import { Target } from './outline.ts'
import { Frame, type TextReader } from './text-box.ts'

export const ImageId = lastingId('PdfImage', 'i_').check(Schema.makeFilter((id) => id.length <= 64))
export type ImageId = typeof ImageId.Type
const pixels = record({ width: Amount, height: Amount })
const encoded = lastingText('PdfImageData', 699052, /^[A-Za-z0-9+/]+={0,2}$/)
const asset = record({ data: encoded, pixels })
export type Asset = typeof asset.Type
export function imageAsset(bytes: Uint8Array): Asset | undefined {
  const size = jpegSize(bytes)
  return size === undefined ? undefined : Schema.decodeUnknownSync(asset)({ data: base64(bytes), pixels: size })
}
export function validAsset(value: Asset): boolean {
  const size = jpegSize(fromBase64(value.data))
  return size?.width === value.pixels.width && size.height === value.pixels.height
}
const image = record({ id: ImageId, target: Target, box: Frame, asset, angle: Schema.optional(Amount) })
export type Picture = typeof image.Type & { readonly clip?: typeof Frame.Type }
const input = taking({
  id: ImageId,
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  box: Frame,
  asset: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
})
const bounds = taking({ id: ImageId, box: Frame })
const revision = Schema.Natural
const crop = taking({ object: ImageId, clip: Schema.NullOr(Frame) })
const ids = Schema.Array(ImageId).check(Schema.isMinLength(1), Schema.isMaxLength(128))
const order = taking({ objects: ids, position: Schema.Literals(['front', 'back']) })
export const CropPicture = crop
export const ImageCrop = taking({ ...crop.fields, revision })
export type ImageCrop = typeof ImageCrop.Encoded
export const OrderPictures = order
export const ImageOrder = taking({ ...order.fields, revision })
export type ImageOrder = typeof ImageOrder.Encoded
export const CropUpdate = record({ object: ImageId, before: Schema.NullOr(Frame), after: Schema.NullOr(Frame) })
export type CropUpdate = typeof CropUpdate.Type
export const OrderUpdate = record({ target: Target, before: ids, after: ids })
export type OrderUpdate = typeof OrderUpdate.Type
export const NewImage = input
export const InsertImage = taking({ ...input.fields, revision })
export type InsertImage = typeof InsertImage.Encoded
export const ResizeImage = bounds
export const SetImageBounds = taking({ ...bounds.fields, revision })
export type SetImageBounds = typeof SetImageBounds.Encoded
export const ImageChange = record({ image, before: Schema.Boolean, after: Schema.Boolean })
export type ImageChange = typeof ImageChange.Type
export const ImageMove = record({ id: ImageId, before: Frame, after: Frame })
export type ImageMove = typeof ImageMove.Type
export interface PlacedImage {
  readonly id: ImageId
  readonly angle?: number
  readonly page: number
  readonly box: typeof Frame.Type
  readonly pixels: Asset['pixels']
  readonly clip?: typeof Frame.Type
}
export interface ImageReader extends TextReader {
  readonly images: ReadonlyMap<ImageId, Picture>
}
export type PlacementUpdate = ImageChange | ImageMove | CropUpdate | OrderUpdate
export interface PlacementState {
  readonly placements?: ImageReader & {
    readonly supports?: (update: PlacementUpdate) => boolean
    readonly apply: (update: PlacementUpdate) => void
  }
}
export function pictureEdits(original: ReadonlyMap<ImageId, Picture>) {
  const images = new Map(original)
  const apply = (update: PlacementUpdate) => {
    if ('image' in update) {
      if (update.after) images.set(update.image.id, update.image)
      else images.delete(update.image.id)
      return
    }
    if ('target' in update) {
      for (const id of update.after) {
        const current = images.get(id)
        if (current === undefined) throw Error('Missing checked PDF picture')
        images.delete(id)
        images.set(id, current)
      }
      return
    }
    if ('object' in update) {
      const current = images.get(update.object)
      if (current === undefined) throw Error('Missing checked PDF picture')
      const item = { ...current }
      if (update.after === null) delete item.clip
      else item.clip = update.after
      images.set(update.object, item)
      return
    }
    const item = images.get(update.id)
    if (item === undefined) throw Error('Missing checked PDF placement')
    images.set(update.id, { ...item, box: update.after })
  }
  return { images, apply }
}
export function visibleImages({ images, targets }: ImageReader): readonly PlacedImage[] {
  const numbers = new Map(targets.map((id, i) => [id, i + 1]))
  return Array.from(images.values(), ({ id, target, box, angle, clip, asset: source }) => ({
    id,
    ...(angle !== undefined && angle !== 0 ? { angle } : {}),
    page: numbers.get(target) ?? 0,
    box,
    pixels: source.pixels,
    ...(clip === undefined ? {} : { clip }),
  })).sort((a, b) => a.page - b.page)
}
export const sameBounds = (a: Picture['box'], b: Picture['box']) =>
  a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height
export function fitsPixels(clip: Picture['box'], pixels: Asset['pixels']) {
  return clip.x + clip.width <= pixels.width && clip.y + clip.height <= pixels.height
}
export function sameClip(a: Picture['clip'] | null, b: Picture['clip'] | null) {
  return a === undefined || a === null
    ? b === undefined || b === null
    : b !== undefined && b !== null && sameBounds(a, b)
}
export function pagePictures(images: ImageReader['images'], target: Picture['target']) {
  return [...images.values()].filter((item) => item.target === target).map((item) => item.id)
}
export function sameIds(a: readonly ImageId[], b: readonly ImageId[]) {
  return a.length === b.length && a.every((id, index) => id === b[index])
}
export function sameImage(a: Picture, b: Picture): boolean {
  return (
    (a.angle ?? 0) === (b.angle ?? 0) &&
    sameClip(a.clip, b.clip) &&
    a.id === b.id &&
    a.target === b.target &&
    sameBounds(a.box, b.box) &&
    a.asset.data === b.asset.data
  )
}
export function insidePage(state: ImageReader, item: Picture): boolean {
  const { target, box } = item
  const space = state.slots.get(target)
  return space !== undefined && box.width <= 1000000 && box.height <= 1000000 && withinCrop(item, space)
}

export function samePictures(images: ImageReader['images'], original: ImageReader['images']) {
  return (
    images.size === original.size &&
    [...new Set([...images.values()].map((picture) => picture.target))].every((target) =>
      sameIds(pagePictures(images, target), pagePictures(original, target)),
    ) &&
    [...images].every(([id, image]) => {
      const old = original.get(id)
      return old !== undefined && sameImage(old, image)
    })
  )
}
