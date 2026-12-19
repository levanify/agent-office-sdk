import { partsOf } from '@office/core'
import { hidesNothing, isShownPlace, shownDeck } from '../model/shown-deck.ts'
import { slideAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { slideText } from './content.ts'

export interface Entry { readonly place: string; readonly shownAt: string; readonly title: string; readonly text: string; readonly role: 'viewer' | 'commenter' | 'editor' }
const inParts = (e: Entry): readonly Entry[] => partsOf(e.text, e.place).map((part) => ({ ...e, ...part }))
export const searchEntries = (deck: DeckReader): readonly Entry[] => entriesOf(deck).flatMap(inParts)
function entriesOf(deck: DeckReader): readonly Entry[] {
  const all = textsOf(deck)
  if (hidesNothing(deck)) return [...all, ...remarksOf(deck)]
  const shown = textsOf(shownDeck(deck, [])), seen = new Map(shown.map((t) => [t.place, t.text]))
  return [...shown, ...all.filter((t) => seen.get(t.place) !== t.text).map((t): Entry => ({ ...t, place: t.role === 'editor' ? t.place : `${t.place}/all`, role: 'editor' })), ...remarksOf(deck)]
}
function textsOf(deck: DeckReader): readonly Entry[] {
  return deck.slides.flatMap((slide) => {
    const title = outlineTitle(deck, slide), shownAt = slideAddress(deck, slide)
    return slideText(deck, slide, 'editor').filter((t) => t.text.trim() !== '').map((t): Entry => ({ place: t.id, shownAt: t.place, title: title === '' ? shownAt : title, text: t.text, role: t.id === `${slide.id}/notes` ? 'editor' : 'viewer' }))
  })
}
const remarksOf = (deck: DeckReader): readonly Entry[] => deck.margin.comments.map((c): Entry => ({ place: c.id, shownAt: deck.addressOf(c.at) ?? '', title: 'Comment', text: [c.text, ...c.replies.map((r) => r.text)].join(' | '), role: isShownPlace(deck, c.at) ? 'commenter' : 'editor' }))
