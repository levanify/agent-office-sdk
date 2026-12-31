import { taking, lastingId, record, placeOf, refuse, type NonEmpty, type Touch } from '@office/core'
import { Schema } from 'effect'
import { Target } from './outline.ts'

export const LinkId = lastingId('PdfLink', 'l_')
export type LinkId = typeof LinkId.Type
const destination = record({ id: LinkId, target: Schema.Int.check(Schema.isGreaterThan(0)) })
export const Destination = destination
export const LinkCommand = taking({ ...destination.fields, edit: Schema.Literal('setLinkTarget') })
export const Retarget = record({ id: LinkId, before: Target, after: Target })
export type Retarget = typeof Retarget.Type
export const SetLinkTarget = record({ ...destination.fields, revision: Schema.Natural })
export type SetLinkTarget = typeof SetLinkTarget.Encoded
export interface PageLink {
  readonly id: LinkId
  readonly rect: readonly [number, number, number, number]
  readonly page: number
  readonly target: number
}
export interface LinkReader {
  readonly targets: readonly (typeof Target.Type)[]
  readonly links: ReadonlyMap<LinkId, typeof Target.Type>
}
export interface LinkWriter extends LinkReader {
  readonly repoint: (id: LinkId, page: typeof Target.Type) => void
}

export interface LinkState {
  readonly destinations?: LinkReader & {
    readonly supports: (change: Retarget) => boolean
    readonly apply: (change: Retarget) => void
  }
}
export function resolve(state: LinkReader, { id, target }: typeof Destination.Type) {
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
