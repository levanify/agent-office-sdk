import { Amount, lastingText, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { Target } from './outline.ts'
import { LinkId } from './links.ts'
import type { Box } from './page-space.ts'

const coordinate = z.int().min(-1000000).max(1000000)
const rectangle = z.strictObject({ left: coordinate, bottom: coordinate, right: coordinate, top: coordinate })
const page = z.int().positive().max(10000)
const name = z.string().regex(/^[A-Za-z][A-Za-z0-9_-]{0,63}$/)
const web = z
  .string()
  .refine((value) => !/[\s\p{Cc}]/u.test(value))
  .check(z.url({ protocol: /^https?$/ }))
  .max(2000)
  .regex(/^https?:\/\/[!-~]+$/)
  .refine((value) => !value.includes('\\') && !/^https?:\/\/[^/?#]*@/.test(value) && !/^https?:\/\/[/?#]/.test(value))
const destination = z.discriminatedUnion('kind', [
  z.strictObject({ kind: z.literal('page'), page }),
  z.strictObject({ kind: z.literal('named'), name, page: page.optional() }),
  z.strictObject({ kind: z.literal('web'), url: web }),
])
export const SetPdfLink = z
  .strictObject({ revision: z.int().nonnegative(), id: LinkId.optional(), page, region: rectangle, destination })
  .readonly()
export type SetPdfLink = z.input<typeof SetPdfLink>
export interface PdfLink {
  readonly id: LinkId
  readonly region: Box
  readonly page: number
  readonly destination:
    | { readonly kind: 'page'; readonly page: number }
    | { readonly kind: 'named'; readonly name: string; readonly page: number }
    | { readonly kind: 'web'; readonly url: string }
}
const number = z.pipe(coordinate, Amount)
export const Anchor = z.pipe(name, lastingText('PdfAnchor', 64))
export type Anchor = z.infer<typeof Anchor>
const Url = z.pipe(web, lastingText('PdfUri', 2000))
export const SavedRegion = record({
  page: Target,
  region: record({ left: number, bottom: number, right: number, top: number }),
  destination: z.discriminatedUnion('kind', [
    record({ kind: z.literal('page'), target: Target }),
    record({ kind: z.literal('named'), name: Anchor }),
    record({ kind: z.literal('web'), url: Url }),
  ]),
})
export type SavedRegion = z.infer<typeof SavedRegion>
export const RegionEdit = record({
  id: LinkId,
  before: SavedRegion.nullable(),
  after: SavedRegion.nullable(),
  anchor: record({ name: Anchor, before: Target.nullable(), after: Target.nullable() }).nullable(),
})
export type RegionEdit = z.infer<typeof RegionEdit>
type PageId = z.infer<typeof Target>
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
  input: z.infer<typeof SetPdfLink>,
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
    const name = Anchor.parse(destination.name)
    const old = state.names.get(name) ?? null
    const after = destination.page === undefined ? old : state.targets[destination.page - 1]
    if (after === null || after === undefined)
      return refuse('invalid', 'Choose a known name or supply a destination page')
    anchor = { name, before: old, after }
  }
  const after = SavedRegion.safeParse({
    page,
    region,
    destination:
      destination.kind === 'web'
        ? destination
        : destination.kind === 'named'
          ? { kind: 'named', name: destination.name }
          : { kind: 'page', target: state.targets[destination.page - 1] },
  })
  if (!after.success) return refuse('invalid', 'Choose an available page')
  return { id: input.id ?? state.next, before, after: after.data, anchor }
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
