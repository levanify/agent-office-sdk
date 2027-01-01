import { Result } from 'effect'
import {
  readAs,
  namesInShort,
  placeFrom,
  type ChangedPlace,
  type ChangesAsked,
  type Recorded,
  type WhatChanged,
} from '@office/core'
import { asTheyStand, deckChartReplies, movedLinks, whereItShows } from '@office/draw'
import { bodyIn } from '../model/shape-body.ts'
import { placeAt } from '../model/address.ts'
import { orderInDeck } from '../model/file-order.ts'
import { DeckChanges, type DeckChange, type Stayed } from '../model/changes.ts'
import type { DeckReader } from '../model/deck.ts'
import { ownId } from '../model/names.ts'
import { readKept } from '../model/parts.ts'
import { bodyText } from '../model/text-body.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { notesOf } from '../model/notes.ts'
import { shorter } from './outline.ts'
import { shownAt, shownPlace } from './places.ts'
import { wordsOf } from './shape-words.ts'

const changesIn = (edits: Recorded['edits']): readonly DeckChange[] =>
  edits.flatMap((e) => {
    const read = readAs(DeckChanges, e.recorded)
    return Result.isSuccess(read) ? read.success.changes : []
  })
const leftOut: Readonly<Partial<Record<Stayed, string>>> = {
  notes: 'the speaker notes',
  books: 'the workbook behind a chart',
  hidden: 'what is hidden',
}
const alsoSaid: Readonly<Partial<Record<Stayed, string>>> = {
  'cut off': 'Cropped pictures came along without the part that was cut off',
  pictures:
    'Some pictures could not be cut to what is shown. They stayed in the other file, and their place here is empty',
  comments: 'Comments stayed in the other file',
}
function stayedIn(edits: Recorded['edits']): readonly string[] {
  const all = [
      ...new Set(
        edits.flatMap((e) => {
          const read = readAs(DeckChanges, e.recorded)
          return Result.isSuccess(read) ? (read.success.stayed ?? []) : []
        }),
      ),
    ],
    names = all.flatMap((s) => leftOut[s] ?? [])
  const said = names.length < 2 ? names.join('') : `${names.slice(0, -1).join(', ')} and ${names.at(-1) ?? ''}`
  return [
    ...(said === ''
      ? []
      : [
          `Copied without ${said}, because some people who may edit this file may not edit the file where that was first written`,
        ]),
    ...all.flatMap((s) => alsoSaid[s] ?? []),
  ]
}
const linksIn = (edits: Recorded['edits']) => changesIn(edits).flatMap((c) => (c.kind === 'link' ? [c] : []))
const added = (recorded: Recorded): readonly string[] =>
  changesIn(recorded.edits).flatMap((c) =>
    c.kind === 'addSlide'
      ? [c.entry.id]
      : c.kind === 'addShape'
        ? [`${c.slide}/${readKept(c.xml).attributes[ownId] ?? ''}`]
        : [],
  )
function textAt(deck: DeckReader, place: string): string {
  const at = placeAt(deck, place)
  if (at === undefined) return ''
  if (at.notes) return notesOf(deck, at.slide.path)
  return at.shape === undefined
    ? outlineTitle(deck, at.slide)
    : at.cell === undefined
      ? wordsOf(deck, at.slide, at.shape)
      : bodyText(bodyIn(at.shape, at.cell))
}
const asWritten = 80,
  withoutLink = (at: string): string => at.split('/t_')[0] ?? at
export function changed(deck: DeckReader, recorded: Recorded, { most }: ChangesAsked): WhatChanged {
  const { moved, all, notes } = movedLinks(linksIn(recorded.edits), linksIn(recorded.undo)),
    onlyLinks = recorded.edits.every((e) => e.edit === 'updateLinks'),
    homes = new Set(
      onlyLinks
        ? all.flatMap((l) => {
            const at = shownPlace(deck, placeFrom(l.at))
            return at === undefined ? [] : [withoutLink(at)]
          })
        : [],
    )
  const written = recorded.touched.flatMap((t) =>
    'writes' in t && t.what !== 'meaning' ? [String(whereItShows(deck.margin, t.writes))] : [],
  )
  const places = new Set(
    [...added(recorded), ...written].flatMap((p) => {
      const at = shownPlace(deck, p),
        whole = at === undefined ? undefined : withoutLink(at)
      return whole === undefined || homes.has(whole) ? [] : [placeFrom(whole)]
    }),
  )
  const links = asTheyStand(moved, ({ link }) => orderInDeck(deck, link.at)).flatMap(
    ({ link, was }): readonly ChangedPlace[] => {
      const at = deck.addressOf(link.at)
      return at === undefined ? [] : [{ place: placeFrom(link.at), shownAt: at, link: link.id, was, text: link.shown }]
    },
  )
  const found = [
    ...links,
    ...asTheyStand([...places], (place) => orderInDeck(deck, place)).flatMap((place): readonly ChangedPlace[] => {
      const at = shownAt(deck, place),
        text = shorter(textAt(deck, place), asWritten)
      return at === undefined ? [] : [{ place, shownAt: at, ...(text === '' ? {} : { text }), wrote: true }]
    }),
  ]
  return {
    places: found.slice(0, most),
    errors: [],
    notWritten: new Set(),
    notes: [
      ...stayedIn(recorded.edits),
      ...notes,
      ...deckChartReplies(deck, recorded),
      ...(found.length > most
        ? [`${found.length - most} more places changed: ${namesInShort(found.slice(most).map((f) => f.shownAt))}`]
        : []),
    ],
  }
}
