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
