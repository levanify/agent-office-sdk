import { isRefusal, type Refusal } from '@office/core'
import { asTheyStand, type Source } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { orderInDeck } from '../model/file-order.ts'
import { linkShown } from './links-in.ts'
import { nearTo } from './places.ts'
import { withoutSource } from './unsourced.ts'

export interface TraceStep { readonly place: string; readonly from: string; readonly value?: string; readonly link?: string }
const sourceInWords = (s: Source): string => ['A source', s.web, s.upload, s.page === undefined ? undefined : `page ${s.page}`, s.quote === undefined ? undefined : `"${s.quote}"`, s.note].filter((x) => x !== undefined).join(', ')

export function traceOf(deck: DeckReader, place: string | undefined): readonly TraceStep[] | Refusal<'invalid'> {
  const near = nearTo(deck, place)
  if (isRefusal(near)) return near
  const { links, sources } = deck.margin, steps = [
    ...links.map((l) => { const value = linkShown(deck, l); return { at: l.at, from: 'Linked from another file', link: l.id, ...(value === '' ? {} : { value }) } }),
    ...sources.map((s) => ({ at: s.at, from: sourceInWords(s) })),
    ...withoutSource(deck, deck.slides.filter((s) => near(s.id))).map(({ at, numbers }) => ({ at, from: 'Typed here or in the uploaded file, without a source', value: numbers.join(', ') })),
  ].filter((s) => near(s.at))
  return asTheyStand(steps, (s) => orderInDeck(deck, s.at)).map(({ at, ...step }) => ({ place: deck.addressOf(at) ?? at, ...step }))
}
