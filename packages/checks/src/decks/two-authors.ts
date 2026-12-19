import { isRefusal, type Refusal } from '@office/core'
import type { DeckReader } from '@office/deck'
import { asFile, TryDeck, type Asked, type LinkedNumber } from './try-deck.ts'

export interface Both { readonly clash: boolean; readonly ended: readonly (DeckReader | Refusal)[]; readonly same: boolean }
export function bothOrders(start: Uint8Array, ann: readonly Asked[], ben: readonly Asked[], linked?: LinkedNumber): Both | Refusal {
  const settings = (names: string) => (linked === undefined ? { names } : { names, linked }), one = new TryDeck(start, settings('ann')), two = new TryDeck(start, settings('ben')), first = one.tries(...ann), second = two.tries(...ben)
  if (isRefusal(first)) return first
  if (isRefusal(second)) return second
  const ended = [[first, second], [second, first]].map((order): DeckReader | Refusal => {
    const file = new TryDeck(start, settings('both'))
    for (const change of order) { const done = file.shared.accept(change.edits, undefined); if ('refusal' in done) return done.refusal }
    return file.deck
  })
  const files = ended.map((e) => (isRefusal(e) ? e.message : Buffer.from(asFile(e)).toString('base64')))
  return { clash: one.shared.clashes(first.touched, second.touched), ended, same: files[0] === files[1] && !ended.some(isRefusal) }
}

export interface TakenBack { readonly left: DeckReader; readonly alone: DeckReader | Refusal }
export function withoutTheFirst(start: Uint8Array, first: Asked, next: (file: TryDeck) => Asked, say: (both: readonly Asked[]) => void, { linked, names: [one, two] }: { readonly linked?: LinkedNumber; readonly names: readonly [string, string] }): TakenBack | undefined {
  const settings = (names: string) => (linked === undefined ? { names } : { names, linked }), ann = new TryDeck(start, settings(one)), done = ann.tries(first)
  if (isRefusal(done)) return undefined
  const ben = new TryDeck(ann.save(), settings(two)), since = next(ben), second = ben.tries(since), alone = new TryDeck(start)
  say([first, since])
  if (isRefusal(second)) return undefined
  const back = ben.shared.accept(done.undo, undefined, {}, 'undo')
  if ('refusal' in back || ben.shared.clashes(back.touched, second.touched)) return undefined
  const without = alone.shared.accept(second.edits, undefined)
  return { left: ben.deck, alone: 'refusal' in without ? without.refusal : alone.deck }
}
