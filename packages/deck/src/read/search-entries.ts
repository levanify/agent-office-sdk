import { slideAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { slideText } from './content.ts'

export interface Entry { readonly place: string; readonly shownAt: string; readonly title: string; readonly text: string; readonly role: 'viewer' | 'commenter' | 'editor' }
const longest = 4_000
export function searchEntries(deck: DeckReader): readonly Entry[] {
  const texts = deck.slides.flatMap((slide) => {
    const title = outlineTitle(deck, slide), shownAt = slideAddress(deck, slide)
    return slideText(deck, slide, 'editor').filter((t) => t.text.trim() !== '').map((t): Entry => ({ place: t.id, shownAt: t.place, title: title === '' ? shownAt : title, text: t.text.slice(0, longest), role: t.id === `${slide.id}/notes` ? 'editor' : 'viewer' }))
  })
  return [...texts, ...deck.margin.comments.map((c): Entry => ({ place: c.id, shownAt: deck.addressOf(c.at) ?? '', title: 'Comment', text: [c.text, ...c.replies.map((r) => r.text)].join(' | ').slice(0, longest), role: 'commenter' }))]
}
