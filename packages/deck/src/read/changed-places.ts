import { namesInShort, placeFrom, type ChangedPlace, type ChangesAsked, type Recorded, type WhatChanged } from '@office/core'
import { movedLinks, whereItShows } from '@office/draw'
import { bodyIn } from '../model/shape-body.ts'
import { placeAt } from '../model/address.ts'
import { DeckChanges, type DeckChange } from '../model/changes.ts'
import type { DeckReader } from '../model/deck.ts'
import { ownId } from '../model/names.ts'
import { readKept } from '../model/parts.ts'
import { bodyText } from '../model/text-body.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { notesOf } from '../model/notes.ts'
import { shorter } from './outline.ts'
import { shownAt, shownPlace } from './places.ts'
import { wordsOf } from './shape-words.ts'

const changesIn = (edits: Recorded['edits']): readonly DeckChange[] => edits.flatMap((e) => { const read = DeckChanges.safeParse(e.recorded); return read.success ? read.data.changes : [] })
const linksIn = (edits: Recorded['edits']) => changesIn(edits).flatMap((c) => (c.kind === 'link' ? [c] : []))
const added = (recorded: Recorded): readonly string[] => changesIn(recorded.edits).flatMap((c) => (c.kind === 'addSlide' ? [c.entry.id] : c.kind === 'addShape' ? [`${c.slide}/${readKept(c.xml).attributes[ownId] ?? ''}`] : []))
function textAt(deck: DeckReader, place: string): string {
  const at = placeAt(deck, place)
  if (at === undefined) return ''
  if (at.notes) return notesOf(deck, at.slide.path)
  return at.shape === undefined ? outlineTitle(deck, at.slide) : at.cell === undefined ? wordsOf(deck, at.slide, at.shape) : bodyText(bodyIn(at.shape, at.cell))
}
const asWritten = 80
export function changed(deck: DeckReader, recorded: Recorded, { most }: ChangesAsked): WhatChanged {
  const { moved, all, notes } = movedLinks(linksIn(recorded.edits), linksIn(recorded.undo)), onlyLinks = recorded.edits.every((e) => e.edit === 'updateLinks'), homes = new Set(onlyLinks ? all.map((l) => shownPlace(deck, placeFrom(l.at))?.split('/t_')[0]) : [])
  const written = recorded.touched.flatMap((t) => ('writes' in t && t.what !== 'meaning' ? [String(whereItShows(deck.margin, t.writes))] : []))
  const places = new Set([...added(recorded), ...written].flatMap((p) => { const at = shownPlace(deck, p); return at === undefined || homes.has(at.split('/t_')[0]) ? [] : [at] }))
  const links = moved.flatMap(({ link, was }): readonly ChangedPlace[] => { const at = deck.addressOf(link.at); return at === undefined ? [] : [{ place: placeFrom(link.at), shownAt: at, was, text: link.shown }] })
  const found = [...links, ...[...places].flatMap((place): readonly ChangedPlace[] => { const at = shownAt(deck, place), text = shorter(textAt(deck, place), asWritten); return at === undefined ? [] : [{ place, shownAt: at, ...(text === '' ? {} : { text }), wrote: true }] })]
  return { places: found.slice(0, most), errors: [], notWritten: new Set(), notes: [...notes, ...(found.length > most ? [`${found.length - most} more places changed: ${namesInShort(found.slice(most).map((f) => f.shownAt))}`] : [])] }
}
