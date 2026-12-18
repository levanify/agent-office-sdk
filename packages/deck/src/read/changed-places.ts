import type { Place, Recorded } from '@office/core'
import { bodyIn } from '../model/shape-body.ts'
import { placeAt } from '../model/address.ts'
import { DeckChanges } from '../model/changes.ts'
import type { DeckReader } from '../model/deck.ts'
import { ownId } from '../model/names.ts'
import { readKept } from '../model/parts.ts'
import { bodyText } from '../model/text-body.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { notesOf } from '../model/notes.ts'
import { shorter } from './outline.ts'
import { shownAt, shownPlace } from './places.ts'
import { wordsOf } from './shape-words.ts'

export interface ChangedPlace { readonly place: Place; readonly shownAt: string; readonly text?: string }
const added = (recorded: Recorded): readonly string[] => recorded.edits.flatMap((e) => {
  const read = DeckChanges.safeParse(e.recorded)
  return !read.success ? [] : read.data.changes.flatMap((c) => (c.kind === 'addSlide' ? [c.entry.id] : c.kind === 'addShape' ? [`${c.slide}/${readKept(c.xml).attributes[ownId] ?? ''}`] : []))
})
function textAt(deck: DeckReader, place: string): string {
  const at = placeAt(deck, place)
  if (at === undefined) return ''
  if (at.notes) return notesOf(deck, at.slide.path)
  return at.shape === undefined ? outlineTitle(deck, at.slide) : at.cell === undefined ? wordsOf(deck, at.slide, at.shape) : bodyText(bodyIn(at.shape, at.cell))
}
export function changed(deck: DeckReader, recorded: Recorded): readonly ChangedPlace[] {
  const written = recorded.touched.flatMap((t) => ('writes' in t && t.what !== 'meaning' ? [String(t.writes)] : []))
  const places = new Set([...added(recorded), ...written].flatMap((p) => { const at = shownPlace(deck, p); return at === undefined ? [] : [at] }))
  return [...places].flatMap((place) => { const at = shownAt(deck, place), text = shorter(textAt(deck, place), 300); return at === undefined ? [] : [{ place, shownAt: at, ...(text === '' ? {} : { text }) }] })
}
