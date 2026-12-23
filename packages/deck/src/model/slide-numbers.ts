import { child, element, mapElements, textOf, withChildren, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import type { SlideEntry } from './slides.ts'
import { footFrom } from './new-slide.ts'
import { textBodyOf } from './shapes.ts'
import { bodyText, paragraphsOf, runsOf } from './text-body.ts'

export function firstSlideNumber(deck: DeckReader): number {
  const raw = deck.tree(deck.main)?.attributes['firstSlideNum']
  if (raw === undefined || !/^\d+$/.test(raw)) return 1
  const first = Number(raw)
  return Number.isSafeInteger(first) ? first : 1
}
export function slideFieldValues(deck: DeckReader): ReadonlyMap<string, string> {
  const start = firstSlideNumber(deck)
  return new Map(deck.slides.map((slide, index) => [slide.path, String(start + index)]))
}
const counter = (e: Element): boolean => e.name === 'a:fld' && e.attributes['type'] === 'slidenum'
export function numberedTree(tree: Element, value: string): Element {
  return mapElements(tree, (e) => {
    if (!counter(e)) return e
    const prior = child(e, 'a:t')
    if (!prior) return withChildren(e, [...e.children, element('a:t', {}, [value])])
    if (textOf(prior) === value) return e
    return withChildren(
      e,
      e.children.map((c) => (c === prior ? withChildren(prior, [value]) : c)),
    )
  })
}

export const numberedOn = (deck: DeckReader, slide: SlideEntry, tree: Element): Element =>
  numberedTree(tree, String(firstSlideNumber(deck) + (deck.numberOf(slide.id) ?? 1) - 1))

export function numberDetails(deck: DeckReader, slide: SlideEntry) {
  const start = firstSlideNumber(deck),
    value = start + (deck.numberOf(slide.id) ?? 1) - 1
  const body = textBodyOf(footFrom(deck.tree(slide.path), 'sldNum'))
  const field = paragraphsOf(body).some((p) => runsOf(p).some((r) => counter(r.element)))
  return {
    start,
    value,
    field,
    format: field && body ? bodyText(numberedTree(body, '{n}')) : null,
    label: body ? bodyText(numberedTree(body, String(value))) : null,
  }
}
