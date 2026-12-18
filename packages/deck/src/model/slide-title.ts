import type { DeckReader } from './deck.ts'
import { textFamily, placeholderType } from './inherit.ts'
import { placeholderOf, shapesOn, textBodyOf } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { bodyText } from './text-body.ts'

export function outlineTitle(deck: Pick<DeckReader, 'tree'>, entry: SlideEntry): string {
  const title = shapesOn(deck.tree(entry.path)).find((s) => { const ph = placeholderOf(s.shown); return ph !== undefined && textFamily(placeholderType(ph)) === 'title' })
  return bodyText(textBodyOf(title?.shown)).replace(/[\n\v]+/g, ' ').trim()
}
