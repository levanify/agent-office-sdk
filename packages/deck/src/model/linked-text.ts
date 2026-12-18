import { isRefusal, refuse, type Refusal } from '@office/core'
import { linksAt, type Link } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { bodyChange, textAt, type TextPlace } from './targets.ts'

export function textLinks(deck: DeckReader, named: 'all' | readonly string[]): readonly Link[] | Refusal<'invalid'> {
  const ofText = (l: Link): boolean => l.kind === 'derived_from'
  if (named === 'all') return deck.margin.links.filter(ofText)
  const found = new Set<Link>()
  for (const at of named) {
    const here = linksAt(deck, at), texts = here.filter(ofText)
    if (texts.length === 0) return refuse('invalid', here.length > 0 ? `${at} is a chart that takes its numbers from another file. Set its data again with setChartData, and the same ranges` : `There is no linked number at ${at}`)
    for (const link of texts) found.add(link)
  }
  return [...found]
}
export function changedFields(deck: DeckReader, links: readonly Link[], change: (body: Element, mark: string, link: Link) => Element): readonly DeckChange[] {
  const bodies = new Map<string, { readonly place: TextPlace; readonly body: Element }>()
  for (const link of links) {
    const cut = link.at.lastIndexOf('/'), home = link.at.slice(0, cut), mark = link.at.slice(cut + 1), place = mark.startsWith('t_') ? textAt(deck, home) : undefined
    if (place === undefined || isRefusal(place)) continue
    bodies.set(home, { place, body: change(bodies.get(home)?.body ?? place.body, mark, link) })
  }
  return [...bodies.values()].map(({ place, body }) => bodyChange(place, body))
}
