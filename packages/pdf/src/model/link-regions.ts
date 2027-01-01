import {
  oneBy,
  taking,
  isAddress,
  readAs,
  Amount,
  lastingText,
  record,
  refuse,
  type Refusal,
  ownData,
} from '@office/core'
import { Result, Schema } from 'effect'
import { Target } from './outline.ts'
import { LinkId } from './links.ts'
import type { Box } from './page-space.ts'

const coordinate = Schema.Int.check(Schema.isGreaterThanOrEqualTo(-1000000), Schema.isLessThanOrEqualTo(1000000))
const rectangle = taking({ left: coordinate, bottom: coordinate, right: coordinate, top: coordinate })
const page = Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(10000))
const name = Schema.String.check(Schema.isPattern(/^[A-Za-z][A-Za-z0-9_-]{0,63}$/))
const web = Schema.String.check(Schema.makeFilter((value) => !/[\s\p{Cc}]/u.test(value)))
  .check(isAddress('https?'))
  .check(
    Schema.isMaxLength(2000),
    Schema.isPattern(/^https?:\/\/[!-~]+$/),
    Schema.makeFilter(
      (value) => !value.includes('\\') && !/^https?:\/\/[^/?#]*@/.test(value) && !/^https?:\/\/[/?#]/.test(value),
    ),
  )
const destination = oneBy('kind', [
  taking({ kind: Schema.Literal('page'), page }),
  taking({ kind: Schema.Literal('named'), name, page: Schema.optional(page) }),
  taking({ kind: Schema.Literal('web'), url: web }),
])
export const SetPdfLink = record({
  revision: Schema.Natural,
  id: Schema.optional(LinkId),
  page,
  region: rectangle,
  destination,
})
export type SetPdfLink = typeof SetPdfLink.Encoded
export interface PdfLink {
  readonly id: LinkId
  readonly region: Box
  readonly page: number
  readonly destination:
    | { readonly kind: 'page'; readonly page: number }
    | { readonly kind: 'named'; readonly name: string; readonly page: number }
    | { readonly kind: 'web'; readonly url: string }
}
const number = coordinate.pipe(Schema.decodeTo(Amount))
export const Anchor = name.pipe(Schema.decodeTo(lastingText('PdfAnchor', 64)))
const readAnchor = ownData(Anchor)
export type Anchor = typeof Anchor.Type
const Url = web.pipe(Schema.decodeTo(lastingText('PdfUri', 2000)))
export const SavedRegion = record({
  page: Target,
  region: record({ left: number, bottom: number, right: number, top: number }),
  destination: oneBy('kind', [
    record({ kind: Schema.Literal('page'), target: Target }),
    record({ kind: Schema.Literal('named'), name: Anchor }),
    record({ kind: Schema.Literal('web'), url: Url }),
  ]),
})
export type SavedRegion = typeof SavedRegion.Type
export const RegionEdit = record({
  id: LinkId,
  before: Schema.NullOr(SavedRegion),
  after: Schema.NullOr(SavedRegion),
  anchor: Schema.NullOr(record({ name: Anchor, before: Schema.NullOr(Target), after: Schema.NullOr(Target) })),
})
export type RegionEdit = typeof RegionEdit.Type
type PageId = typeof Target.Type
export interface RegionData {
  readonly entries: ReadonlyMap<LinkId, SavedRegion>
  readonly names: ReadonlyMap<Anchor, PageId>
}
export interface Regions extends RegionData {
  readonly targets: readonly PageId[]
  readonly bounds: (id: PageId) => Box | undefined
  readonly next: LinkId
  readonly supports: (update: RegionEdit) => boolean
  readonly apply: (update: RegionEdit) => void
}
export interface RegionState {
  readonly regions?: Regions
}
export function inCrop(box: Box | undefined, { left, right, bottom, top }: Box) {
  return (
    box !== undefined &&
    left >= box.left &&
    bottom >= box.bottom &&
    right <= box.right &&
    top <= box.top &&
    right > left &&
    top > bottom
  )
}
export function resolveRegion(
  state: Regions,
  input: typeof SetPdfLink.Type,
): RegionEdit | Refusal<'deleted' | 'invalid'> {
  const { destination, region } = input
  const page = state.targets[input.page - 1],
    before = input.id === undefined ? null : state.entries.get(input.id)
  if (before === undefined) return refuse('deleted', 'Choose an existing PDF link')
  if (
    page === undefined ||
    !inCrop(state.bounds(page), region) ||
    (before !== null && !inCrop(state.bounds(before.page), before.region))
  )
    return refuse('invalid', 'Choose a link region inside the visible page')
  let anchor: RegionEdit['anchor'] = null
  if (destination.kind === 'named') {
    const name = readAnchor(destination.name)
    const old = state.names.get(name) ?? null
    const after = destination.page === undefined ? old : state.targets[destination.page - 1]
    if (after === null || after === undefined)
      return refuse('invalid', 'Choose a known name or supply a destination page')
    anchor = { name, before: old, after }
  }
  const after = readAs(SavedRegion, {
    page,
    region,
    destination:
      destination.kind === 'web'
        ? destination
        : destination.kind === 'named'
          ? { kind: 'named', name: destination.name }
          : { kind: 'page', target: state.targets[destination.page - 1] },
  })
  if (Result.isFailure(after)) return refuse('invalid', 'Choose an available page')
  return { id: input.id ?? state.next, before, after: after.success, anchor }
}
export function changedRegions(data: RegionData, { id, after, anchor }: RegionEdit): RegionData {
  const entries = new Map(data.entries),
    names = new Map(data.names)
  if (after === null) entries.delete(id)
  else entries.set(id, after)
  if (anchor !== null) {
    if (anchor.after === null) names.delete(anchor.name)
    else names.set(anchor.name, anchor.after)
  }
  return { entries, names }
}
export function visibleRegions(data: RegionData, targets: readonly PageId[]): readonly PdfLink[] {
  const indices = new Map(targets.map((id, index) => [id, index + 1]))
  const result: PdfLink[] = []
  for (const [id, { page, region, destination: dest }] of data.entries) {
    const source = indices.get(page)
    if (source === undefined) continue
    if (dest.kind === 'web') result.push({ id, page: source, region, destination: dest })
    else {
      const target = dest.kind === 'named' ? data.names.get(dest.name) : dest.target
      const page = target === undefined ? undefined : indices.get(target)
      if (page !== undefined)
        result.push({
          id,
          page: source,
          region,
          destination: dest.kind === 'named' ? { ...dest, page } : { kind: 'page', page },
        })
    }
  }
  return result
}
