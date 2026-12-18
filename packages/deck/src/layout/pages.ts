import { ParagraphCache, type FontBook, type PageDrawing, type Pages } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { drawPage, type DrawnPage } from './draw-page.ts'

export function pageDrawing(deck: DeckReader, index: number, drawn: DrawnPage): PageDrawing {
  const entry = deck.slides[index], title = entry === undefined ? '' : outlineTitle(deck, entry)
  return { title: title === '' ? `Slide ${index + 1}` : title, ...deck.size, instructions: [...drawn.background, ...drawn.behind.flatMap((s) => s.instructions), ...drawn.shapes.flatMap((s) => s.instructions)], notExact: drawn.notExact }
}
export function deckPages(deck: DeckReader, fonts: FontBook | ParagraphCache): Pages {
  const cache = fonts instanceof ParagraphCache ? fonts : new ParagraphCache(fonts), known = new Map<number, PageDrawing>()
  return {
    count: deck.slides.length,
    page: (index) => {
      const entry = deck.slides[index], before = known.get(index)
      if (entry === undefined || before !== undefined) return before
      const drawn = drawPage(deck, entry, cache), page = drawn === undefined ? undefined : pageDrawing(deck, index, drawn)
      if (page !== undefined) known.set(index, page)
      return page
    },
    media: deck.media,
  }
}
