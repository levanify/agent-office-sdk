import { defineStates } from '@office/core'

export interface Spot { readonly block: string; readonly at: number; readonly endOfLine?: true }
export interface Stretch { readonly from: Spot; readonly to: Spot }
export interface Slice { readonly from: number; readonly to: number }
export interface Draft extends Slice { readonly block: string; readonly text: string; readonly composing: Slice | undefined }
export type Unit = 'letter' | 'word' | 'paragraph'
export interface Pulling { readonly by: Unit; readonly held: Stretch }
export interface Writing {
  readonly anchor: Spot
  readonly head: Spot
  readonly column: number | undefined
  readonly draft: Draft | undefined
  readonly pulling: Pulling | undefined
}
export interface Typed extends Slice { readonly block: string; readonly shown: string; readonly text: string; readonly caret: number; readonly composing: Slice | undefined }
export type WritingEvent =
  | { readonly kind: 'choose'; readonly anchor: Spot; readonly head: Spot; readonly column?: number | undefined }
  | { readonly kind: 'pull'; readonly by: Unit; readonly held: Stretch }
  | { readonly kind: 'pullTo'; readonly over: Stretch; readonly order: -1 | 0 | 1 }
  | { readonly kind: 'letGo' }
  | { readonly kind: 'type'; readonly typed: Typed }
  | { readonly kind: 'written' }
  | { readonly kind: 'dropped' }
  | { readonly kind: 'rebased'; readonly from: number; readonly to: number }
  | { readonly kind: 'moved'; readonly anchor: Spot; readonly head: Spot }

export const sameSpot = (a: Spot, b: Spot): boolean => a.block === b.block && a.at === b.at && a.endOfLine === b.endOfLine
export const samePlace = (a: Spot, b: Spot): boolean => a.block === b.block && a.at === b.at
export const nothingChosen = ({ anchor, head }: Pick<Writing, 'anchor' | 'head'>): boolean => samePlace(anchor, head)
export const withDraft = (saved: string, { from, to, text }: Pick<Draft, 'from' | 'to' | 'text'>): string => saved.slice(0, from) + text + saved.slice(to)
export const savedOffset = (draft: Draft | undefined, block: string, at: number): number => {
  if (draft?.block !== block || at <= draft.from) return at
  const after = at - draft.text.length + draft.to - draft.from
  return after >= draft.to ? after : draft.from
}

function typedOver(draft: Draft | undefined, { block, from, to, shown, text, composing }: Typed): Draft {
  if (draft === undefined) return { block, from, to, text, composing }
  const end = draft.from + draft.text.length, start = Math.min(from, draft.from), stop = Math.max(to, end)
  return { block, from: start, to: draft.to + stop - end, text: shown.slice(start, from) + text + shown.slice(to, stop), composing }
}
function pulledTo(s: Writing, { over, order }: Extract<WritingEvent, { readonly kind: 'pullTo' }>): Writing {
  if (s.pulling === undefined) return s
  const { held } = s.pulling, anchor = order < 0 ? held.to : held.from, head = order < 0 ? over.from : order > 0 ? over.to : held.to
  return sameSpot(anchor, s.anchor) && sameSpot(head, s.head) ? s : { ...s, anchor, head, column: undefined }
}
export const writing = defineStates({
  name: 'writing',
  start: (at: Spot): Writing => ({ anchor: at, head: at, column: undefined, draft: undefined, pulling: undefined }),
  step: (s: Writing, event: WritingEvent): Writing => {
    switch (event.kind) {
      case 'choose': return s.draft !== undefined || (sameSpot(s.anchor, event.anchor) && sameSpot(s.head, event.head) && s.column === event.column) ? s : { ...s, anchor: event.anchor, head: event.head, column: event.column }
      case 'pull': return s.draft !== undefined ? s : { anchor: event.held.from, head: event.held.to, column: undefined, draft: undefined, pulling: { by: event.by, held: event.held } }
      case 'pullTo': return pulledTo(s, event)
      case 'letGo': return s.pulling === undefined ? s : { ...s, pulling: undefined }
      case 'type': {
        const { typed } = event, spot = { block: typed.block, at: typed.caret }
        if (s.draft !== undefined && s.draft.block !== typed.block) return s
        const unchanged = typed.from === typed.to && typed.text === '' && (s.draft === undefined || s.draft.composing === typed.composing)
        return { anchor: spot, head: spot, column: undefined, pulling: undefined, draft: unchanged ? s.draft : typedOver(s.draft, typed) }
      }
      case 'written': return s.draft === undefined ? s : { ...s, draft: undefined }
      case 'dropped': {
        if (s.draft === undefined) return s
        const spot = { block: s.draft.block, at: s.draft.from }
        return { anchor: spot, head: spot, column: undefined, draft: undefined, pulling: undefined }
      }
      case 'rebased': {
        if (s.draft === undefined || (s.draft.from === event.from && s.draft.to === event.to)) return s
        const by = event.from - s.draft.from, along = (spot: Spot): Spot => ({ block: spot.block, at: spot.at + by }), { composing } = s.draft
        return { ...s, anchor: along(s.anchor), head: along(s.head), draft: { ...s.draft, from: event.from, to: event.to, composing: composing === undefined ? undefined : { from: composing.from + by, to: composing.to + by } } }
      }
      case 'moved': return sameSpot(s.anchor, event.anchor) && sameSpot(s.head, event.head) ? s : { ...s, anchor: event.anchor, head: event.head, pulling: undefined }
    }
  },
})
