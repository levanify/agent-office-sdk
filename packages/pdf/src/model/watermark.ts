import { Amount, lastingText, record, refuse } from '@office/core'
import { z } from 'zod'
import { PageSelection, FurniturePages, type Template } from './page-furniture.ts'
import { ImageId } from './placed-image.ts'
import { dimensions, type PageSpace } from './page-space.ts'
const layer = z.enum(['background', 'foreground'])
const asset = z
  .union([
    z.strictObject({
      text: z
        .string()
        .min(1)
        .max(64)
        .regex(/^[ -~]+$/),
    }),
    z.strictObject({ image: ImageId }),
  ])
  .nullable()
const opacity = z.number().min(0.01).max(1)
const mark = z.strictObject({ pages: PageSelection, layer, asset, opacity })
export const WatermarkInput = mark.readonly()
export const Watermark = mark.extend({ revision: z.int().nonnegative() })
export type Watermark = z.input<typeof Watermark>
export const WatermarkCommand = mark.extend({ edit: z.literal('watermark') })
const value = record({
  pages: FurniturePages,
  layer,
  asset: z.union([record({ text: lastingText('WatermarkText', 64, /^[ -~]+$/) }), record({ image: ImageId })]),
  opacity: z.pipe(opacity, Amount),
})
export type Stamp = z.output<typeof value>
export const Stamps = z.array(value).max(2).readonly()
export type Stamps = z.output<typeof Stamps>
export const StampUpdate = record({ layer, before: value.nullable(), after: value.nullable() })
export type StampUpdate = z.output<typeof StampUpdate>
export type VisibleStamp = {
  readonly all: boolean
  readonly layer: z.output<typeof layer>
  readonly asset: { readonly text: string } | { readonly image: string }
  readonly opacity: number
}
import type { Labels } from './bates.ts'
export interface Markings {
  readonly bates?: Labels | undefined
  readonly template: Template | null
  readonly watermarks: Stamps
}
export function changeStamp(stamps: Stamps, change: StampUpdate) {
  const next = stamps.filter((mark) => mark.layer !== change.layer)
  if (change.after !== null) next.push(change.after)
  return next.sort((left, right) => (left.layer === right.layer ? 0 : left.layer === 'background' ? -1 : 1))
}
export function markedPages<T extends { readonly id: string }>(pages: readonly T[], marks: Stamps) {
  if (marks.length === 0) return pages
  const available = new Set(pages.map((p) => p.id))
  const selected = marks.map(({ pages, layer, asset, opacity }) => ({
    ids: pages === 'all' ? undefined : new Set<string>(pages),
    mark: Object.freeze({ all: pages === 'all', layer, asset, opacity }),
  }))
  for (const { ids } of selected)
    if (ids !== undefined)
      for (const id of ids) if (!available.has(id)) return refuse('deleted', 'A watermarked page no longer exists')
  return pages.map((page) => {
    const watermarks = selected.flatMap(({ mark, ids }) => (ids?.has(page.id) === false ? [] : [mark]))
    return watermarks.length === 0 ? page : { ...page, watermarks: Object.freeze(watermarks) }
  })
}
export function markBox(page: PageSpace, across: number, down: number) {
  const { width, height } = dimensions(page)
  const size = Math.min((width * 0.72) / across, (height * 0.48) / down)
  return { x: (width - across * size) / 2, y: (height - down * size) / 2, width: across * size, height: down * size }
}
