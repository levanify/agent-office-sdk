import { quotedAddress } from '../model/comment-anchor.ts'
import type { DeckView } from './deck-view.ts'

export function wordsChosen({ writing }: Pick<DeckView, 'writing'>): string | undefined {
  if (writing === undefined) return undefined
  const { from, to } = writing.part
  return quotedAddress(writing.at, writing.saved, from, to)
}
export function commentTarget(
  view: DeckView,
  words: string | undefined,
): { readonly says: string; readonly at: string } {
  if (words !== undefined) return { says: 'the selected words', at: words }
  const { number, slide, shapes } = view.look,
    [only] = shapes
  return only === undefined || shapes.length > 1
    ? { says: `slide ${number}`, at: slide }
    : { says: only.name, at: view.addressOf(only.id) }
}
