import { isRefusal, namesInShort, type Refusal } from '@office/core'
import { asTheyStand, fromLink, fromNowhere, isAskedFor, sourceInWords, type SourceKind, type TraceStep } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { orderInDeck } from '../model/file-order.ts'
import { linkShown } from './links-in.ts'
import { nearTo } from './places.ts'
import { isOn, numbersOn, withoutSource } from './unsourced.ts'

export function traceOf(deck: DeckReader, place: string | undefined, only: SourceKind | undefined): readonly TraceStep[] | Refusal<'invalid'> {
  const near = nearTo(deck, place)
  if (isRefusal(near)) return near
  const { links, sources } = deck.margin, slides = deck.slides.filter((s) => near(s.id)), valueAt = (at: string): string => namesInShort(numbersOn(deck, slides.filter((s) => at.startsWith(s.id))).filter(isOn(at)).flatMap((n) => n.numbers))
  const steps = [
    ...links.map((l) => ({ at: l.at, from: fromLink, kind: 'linked' as const, link: l.id, value: linkShown(deck, l) })),
    ...sources.map((s) => ({ at: s.at, from: sourceInWords(s), kind: 'cited' as const, value: valueAt(s.at) })),
    ...withoutSource(deck, slides).map(({ at, numbers }) => ({ at, from: fromNowhere, kind: 'no_source' as const, value: numbers.join(', ') })),
  ].filter(isAskedFor(only)).filter((s) => near(s.at) && deck.addressOf(s.at) !== undefined)
  return asTheyStand(steps, (s) => orderInDeck(deck, s.at)).map(({ at, value, ...step }) => ({ ...(step.kind === 'no_source' ? { at } : {}), place: deck.addressOf(at) ?? at, ...step, ...(value === '' ? {} : { value }) }))
}
