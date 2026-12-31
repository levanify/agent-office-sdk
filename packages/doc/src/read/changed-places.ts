import { Result } from 'effect'
import {
  readAs,
  namesInShort,
  placeFrom,
  type ChangedPlace,
  type ChangesAsked,
  type Place,
  type Recorded,
  type WhatChanged,
} from '@office/core'
import { asTheyStand, chartReplies, chartsIn, movedLinks, whereItShows } from '@office/draw'
import { elementsOf } from '@office/ooxml'
import { chartsRead } from '../model/charts.ts'
import type { DocReader } from '../model/doc.ts'
import { orderInDocument } from '../model/file-order.ts'
import { readBlocks, readKept, Steps } from '../model/steps.ts'
import { idOf } from '../model/tree.ts'
import { shorter, textOfBlock } from './block-words.ts'
import { blockIn, placeAt, shownAt } from './places.ts'

const stepsIn = (edits: Recorded['edits']) =>
  edits.flatMap((e) => {
    const read = readAs(Steps, e.recorded)
    return Result.isSuccess(read) ? read.success.steps : []
  })
const linksIn = (edits: Recorded['edits']) => stepsIn(edits).flatMap((s) => (s.kind === 'link' ? [s] : []))
const added = (doc: DocReader, recorded: Recorded): readonly Place[] =>
  stepsIn(recorded.edits)
    .flatMap((s) =>
      s.kind === 'put'
        ? readBlocks(s.xml)
        : s.kind === 'part' && s.part?.xml !== undefined && /\.(header|footer)\+xml$/.test(s.part.type)
          ? elementsOf(readKept(s.part.xml))
          : [],
    )
    .flatMap((b) => placeAt(doc, idOf(b)) ?? [])
const asWritten = 80
const writesText: ReadonlySet<string> = new Set(['setText', 'setTableCells'])
const drawnIn = (edits: Recorded['edits']): number =>
  edits
    .flatMap((e) => {
      const read = readAs(Steps, e.recorded)
      return Result.isSuccess(read) ? read.success.steps : []
    })
    .reduce(
      (sum, s) =>
        s.kind === 'instead' ? sum + [...s.xml.matchAll(/<(?:w:drawing|w:pict|w:object)[ >]/g)].length : sum,
      0,
    )
function drawingsGone({ edits, undo }: Recorded): readonly string[] {
  const gone = edits.some((e) => writesText.has(e.edit)) ? drawnIn(undo) - drawnIn(edits) : 0
  return gone <= 0
    ? []
    : [
        `${gone} ${gone === 1 ? 'picture or drawing' : 'pictures or drawings'} stood in the text that was replaced, and went with it`,
      ]
}
export function changed(doc: DocReader, recorded: Recorded, { most }: ChangesAsked): WhatChanged {
  const { moved, all, notes } = movedLinks(linksIn(recorded.edits), linksIn(recorded.undo)),
    onlyLinks = recorded.edits.every((e) => e.edit === 'updateLinks'),
    places = new Map<string, ChangedPlace>()
  const homeOf = (place: Place): Place => {
      const home = blockIn(doc, place)
      return home === undefined ? place : placeFrom(doc.placeOf(home.id))
    },
    homes = new Set(onlyLinks ? all.map((l) => homeOf(placeFrom(l.id))) : [])
  for (const place of [
    ...recorded.touched.flatMap((t) =>
      'writes' in t && t.what !== 'meaning' ? [whereItShows(doc.margin, t.writes)] : [],
    ),
    ...added(doc, recorded),
  ]) {
    const home = blockIn(doc, place),
      at = shownAt(doc, place),
      own = homeOf(place),
      text =
        home === undefined || home.element.name === 'w:body' || home.element.name === 'w:sectPr'
          ? ''
          : shorter(textOfBlock(doc, home.element), asWritten)
    if (at !== undefined && !homes.has(own))
      places.set(own, { place: own, shownAt: at, ...(text === '' ? {} : { text }), wrote: true })
  }
  const found = [
    ...asTheyStand(moved, ({ link }) => orderInDocument(doc, link.at)).flatMap(
      ({ link, was }): readonly ChangedPlace[] => {
        const at = doc.addressOf(link.at)
        return at === undefined
          ? []
          : [{ place: homeOf(placeFrom(link.id)), shownAt: at, link: link.id, was, text: link.shown }]
      },
    ),
    ...asTheyStand([...places.values()], ({ place }) => orderInDocument(doc, place)),
  ]
  return {
    places: found.slice(0, most),
    errors: [],
    notWritten: new Set(),
    notes: [
      ...notes,
      ...drawingsGone(recorded),
      ...chartReplies(recorded.undo, chartsIn(chartsRead(doc))),
      ...(found.length > most
        ? [`${found.length - most} more places changed: ${namesInShort(found.slice(most).map((f) => f.shownAt))}`]
        : []),
    ],
  }
}
