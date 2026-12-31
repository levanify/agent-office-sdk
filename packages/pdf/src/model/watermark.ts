import { listOf, taking, Amount, lastingText, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { PageSelection, FurniturePages, type Template } from './page-furniture.ts'
import { ImageId } from './placed-image.ts'
import { dimensions, type PageSpace } from './page-space.ts'
const layer = Schema.Literals(['background', 'foreground'])
const asset = Schema.NullOr(
  Schema.Union([
    taking({
      text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(64), Schema.isPattern(/^[ -~]+$/)),
    }),
    taking({ image: ImageId }),
  ]),
)
const opacity = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.01), Schema.isLessThanOrEqualTo(1))
const mark = record({ pages: PageSelection, layer, asset, opacity })
export const WatermarkInput = mark
export const Watermark = taking({ ...mark.fields, revision: Schema.Natural })
export type Watermark = typeof Watermark.Encoded
export const WatermarkCommand = taking({ ...mark.fields, edit: Schema.Literal('watermark') })
const value = record({
  pages: FurniturePages,
  layer,
  asset: Schema.Union([record({ text: lastingText('WatermarkText', 64, /^[ -~]+$/) }), record({ image: ImageId })]),
  opacity: opacity.pipe(Schema.decodeTo(Amount)),
})
export type Stamp = typeof value.Type
export const Stamps = listOf(value).check(Schema.isMaxLength(2))
export type Stamps = typeof Stamps.Type
export const StampUpdate = record({ layer, before: Schema.NullOr(value), after: Schema.NullOr(value) })
export type StampUpdate = typeof StampUpdate.Type
export type VisibleStamp = {
  readonly all: boolean
  readonly layer: typeof layer.Type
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
