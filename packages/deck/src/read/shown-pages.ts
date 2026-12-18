import { isRefusal, type Refusal } from '@office/core'
import type { FontBook, Pages, ParagraphCache } from '@office/draw'
import { deckPages } from '../layout/pages.ts'
import type { DeckReader } from '../model/deck.ts'
import { found, partOf } from './places.ts'

export function pages(deck: DeckReader, asked: string | undefined, fonts: FontBook | ParagraphCache): Pages | Refusal {
  const place = partOf(asked), all = deckPages(deck, fonts), at = place === undefined ? undefined : found(deck, place)
  if (at === undefined) return all
  if (isRefusal(at)) return at
  const index = deck.slides.findIndex((s) => s.id === at.slide.id)
  return { count: 1, page: (i) => (i === 0 ? all.page(index) : undefined), media: all.media }
}
