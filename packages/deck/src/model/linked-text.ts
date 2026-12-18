import { isRefusal } from '@office/core'
import type { Link } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { marksIn } from './link-fields.ts'
import { bodyChange, textAt, type TextPlace } from './targets.ts'

export interface ChangedFields { readonly changes: readonly DeckChange[]; readonly reached: readonly Link[] }
export function changedFields(deck: DeckReader, links: readonly Link[], change: (body: Element, mark: string, link: Link) => Element): ChangedFields {
  const reached: Link[] = []
  const bodies = new Map<string, { readonly place: TextPlace; readonly body: Element }>()
  for (const link of links) {
    const cut = link.at.lastIndexOf('/'), home = link.at.slice(0, cut), mark = link.at.slice(cut + 1), place = mark.startsWith('t_') ? textAt(deck, home) : undefined
    if (place === undefined || isRefusal(place) || !marksIn(place.body).includes(mark)) continue
    reached.push(link)
    bodies.set(home, { place, body: change(bodies.get(home)?.body ?? place.body, mark, link) })
  }
  return { changes: [...bodies.values()].map(({ place, body }) => bodyChange(place, body)), reached }
}
