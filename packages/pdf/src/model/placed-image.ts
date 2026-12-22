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
export type Picture = z.infer<typeof image>
const input = z.strictObject({ id: ImageId, page: z.int().positive(), box: Frame, asset: z.string().min(1).max(256) })
const bounds = z.strictObject({ id: ImageId, box: Frame })
const revision = z.int().nonnegative()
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
}
export interface ImageReader extends TextReader {
  readonly images: ReadonlyMap<ImageId, Picture>
}
export type PlacementUpdate = ImageChange | ImageMove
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
    const item = images.get(update.id)
    if (item === undefined) throw Error('Missing checked PDF placement')
    images.set(update.id, { ...item, box: update.after })
  }
  return { images, apply }
}
export function visibleImages({ images, targets }: ImageReader): readonly PlacedImage[] {
  const numbers = new Map(targets.map((id, i) => [id, i + 1]))
  return Array.from(images.values(), ({ id, target, box, angle, asset: source }) => ({
    id,
    ...(angle !== undefined && angle !== 0 ? { angle } : {}),
    page: numbers.get(target) ?? 0,
    box,
    pixels: source.pixels,
  })).sort((a, b) => a.page - b.page)
}
export const sameBounds = (a: Picture['box'], b: Picture['box']) =>
  a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height
export function sameImage(a: Picture, b: Picture): boolean {
  return (
    (a.angle ?? 0) === (b.angle ?? 0) &&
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
