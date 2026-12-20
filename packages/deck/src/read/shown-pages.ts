import type { SlideOutput } from '@office/core'
import { isRefusal, type Refusal } from '@office/core'
import type { FontBook, Pages, ParagraphCache } from '@office/draw'
import { printSlides } from '../layout/print-slides.ts'
import { deckPages } from '../layout/pages.ts'
import type { DeckReader } from '../model/deck.ts'
import { found, partOf } from './places.ts'

export function pages(deck: DeckReader, asked: string | undefined, fonts: FontBook | ParagraphCache, slides?: SlideOutput): Pages | Refusal {
  if (slides !== undefined) return printSlides(deck, fonts, slides)
  const place = partOf(asked), all = deckPages(deck, fonts), at = place === undefined ? undefined : found(deck, place)
  if (at === undefined) return all
  if (isRefusal(at)) return at
  const index = deck.slides.findIndex((s) => s.id === at.slide.id)
  return { count: 1, page: (i) => (i === 0 ? all.page(index) : undefined), media: all.media }
}
