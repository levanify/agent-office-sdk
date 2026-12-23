import { Amount, lastingId, lastingText, record } from '@office/core'
import { base64, fromBase64 } from '@office/draw'
import { z } from 'zod'
import { withinCrop } from './image-geometry.ts'
import { jpegSize } from './jpeg.ts'
import { Target } from './outline.ts'
import { Frame, type TextReader } from './text-box.ts'

export const ImageId = lastingId('PdfImage', 'i_').refine((id) => id.length <= 64)
export type ImageId = z.infer<typeof ImageId>
const pixels = record({ width: Amount, height: Amount })
const encoded = lastingText('PdfImageData', 699052, /^[A-Za-z0-9+/]+={0,2}$/)
const asset = record({ data: encoded, pixels })
export type Asset = z.infer<typeof asset>
export function imageAsset(bytes: Uint8Array): Asset | undefined {
  const size = jpegSize(bytes)
  return size === undefined ? undefined : asset.parse({ data: base64(bytes), pixels: size })
}
export function validAsset(value: Asset): boolean {
  const size = jpegSize(fromBase64(value.data))
  return size?.width === value.pixels.width && size.height === value.pixels.height
}
const image = record({ id: ImageId, target: Target, box: Frame, asset, angle: Amount.optional() })
export type Picture = z.infer<typeof image> & { readonly clip?: z.infer<typeof Frame> }
const input = z.strictObject({ id: ImageId, page: z.int().positive(), box: Frame, asset: z.string().min(1).max(256) })
const bounds = z.strictObject({ id: ImageId, box: Frame })
const revision = z.int().nonnegative()
const crop = z.strictObject({ object: ImageId, clip: Frame.nullable() })
const ids = z.array(ImageId).min(1).max(128).readonly()
const order = z.strictObject({ objects: ids, position: z.enum(['front', 'back']) })
export const CropPicture = crop.readonly()
export const ImageCrop = crop.extend({ revision }).readonly()
export type ImageCrop = z.input<typeof ImageCrop>
export const OrderPictures = order.readonly()
export const ImageOrder = order.extend({ revision }).readonly()
export type ImageOrder = z.input<typeof ImageOrder>
export const CropUpdate = record({ object: ImageId, before: Frame.nullable(), after: Frame.nullable() })
export type CropUpdate = z.infer<typeof CropUpdate>
export const OrderUpdate = record({ target: Target, before: ids, after: ids })
export type OrderUpdate = z.infer<typeof OrderUpdate>
export const NewImage = input.readonly()
export const InsertImage = input.extend({ revision }).readonly()
export type InsertImage = z.input<typeof InsertImage>
export const ResizeImage = bounds.readonly()
export const SetImageBounds = bounds.extend({ revision }).readonly()
export type SetImageBounds = z.input<typeof SetImageBounds>
export const ImageChange = record({ image, before: z.boolean(), after: z.boolean() })
export type ImageChange = z.infer<typeof ImageChange>
export const ImageMove = record({ id: ImageId, before: Frame, after: Frame })
export type ImageMove = z.infer<typeof ImageMove>
export interface PlacedImage {
  readonly id: ImageId
  readonly angle?: number
  readonly page: number
  readonly box: z.infer<typeof Frame>
  readonly pixels: Asset['pixels']
  readonly clip?: z.infer<typeof Frame>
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
