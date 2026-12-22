import { lastingId, record, placeOf, refuse, type NonEmpty, type Touch } from '@office/core'
import { z } from 'zod'
import { Target } from './outline.ts'

export const LinkId = lastingId('PdfLink', 'l_')
export type LinkId = z.infer<typeof LinkId>
const destination = z.strictObject({ id: LinkId, target: z.int().positive() })
export const Destination = destination.readonly()
export const LinkCommand = destination.extend({ edit: z.literal('setLinkTarget') })
export const Retarget = record({ id: LinkId, before: Target, after: Target })
export type Retarget = z.infer<typeof Retarget>
export const SetLinkTarget = destination.extend({ revision: z.int().nonnegative() }).readonly()
export type SetLinkTarget = z.input<typeof SetLinkTarget>
export interface PageLink {
  readonly id: LinkId
  readonly rect: readonly [number, number, number, number]
  readonly page: number
  readonly target: number
}
export interface LinkReader {
  readonly targets: readonly z.infer<typeof Target>[]
  readonly links: ReadonlyMap<LinkId, z.infer<typeof Target>>
}
export interface LinkWriter extends LinkReader {
  readonly repoint: (id: LinkId, page: z.infer<typeof Target>) => void
}

export interface LinkState {
  readonly destinations?: LinkReader & {
    readonly supports: (change: Retarget) => boolean
    readonly apply: (change: Retarget) => void
  }
}
export function resolve(state: LinkReader, { id, target }: z.infer<typeof Destination>) {
  const before = state.links.get(id),
    after = state.targets[target - 1]
  if (before === undefined) return refuse('deleted', 'That link no longer exists')
  if (after === undefined) return refuse('invalid', 'Choose a destination within this file')
  return { id, before, after }
}
export function check(state: LinkReader, { id, before, after }: Retarget) {
  if (!state.links.has(id) || !state.targets.includes(after))
    return refuse('deleted', 'That link or destination no longer exists')
  return state.links.get(id) === before ? undefined : refuse('changed_since', 'The link destination changed')
}
export function touches(_state: LinkReader | LinkState, { id, after }: Retarget): NonEmpty<Touch> {
  return [
    { writes: placeOf(id), what: 'content' },
    { uses: placeOf(after), what: 'existence' },
  ]
}
