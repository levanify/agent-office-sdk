import { isRefusal } from '@office/core'
import type { Link } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { bodyChange, textAt, type TextPlace } from './targets.ts'

export function changedFields(deck: DeckReader, links: readonly Link[], change: (body: Element, mark: string, link: Link) => Element): readonly DeckChange[] {
  const bodies = new Map<string, { readonly place: TextPlace; readonly body: Element }>()
  for (const link of links) {
    const cut = link.at.lastIndexOf('/'), home = link.at.slice(0, cut), mark = link.at.slice(cut + 1), place = mark.startsWith('t_') ? textAt(deck, home) : undefined
    if (place === undefined || isRefusal(place)) continue
    bodies.set(home, { place, body: change(bodies.get(home)?.body ?? place.body, mark, link) })
  }
  return [...bodies.values()].map(({ place, body }) => bodyChange(place, body))
}
