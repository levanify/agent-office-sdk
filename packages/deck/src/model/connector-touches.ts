import { placeFrom, type NonEmpty, type Touch } from '@office/core'
import { everyElement } from '@office/ooxml'
import { touchesOf } from './change-touches.ts'
import type { DeckChanges } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { readKept } from './parts.ts'
import { everyShape, idOfShape, numberOfShape } from './shape-tree.ts'

export function withConnectorTargets(deck: DeckReader, all: DeckChanges): NonEmpty<Touch> {
  const base = touchesOf(deck, all)
  const targets = new Set<string>()
  for (const change of all.changes) {
    if (
      change.kind !== 'addShape' &&
      !(change.kind === 'shapePiece' && (change.piece === 'about' || change.piece === 'all'))
    )
      continue
    if (!change.xml.includes('a:stCxn') && !change.xml.includes('a:endCxn')) continue
    const slide = deck.slide(change.slide)
    if (slide === undefined) continue
    const shapes = everyShape(deck.tree(slide.path))
    for (const node of everyElement(readKept(change.xml))) {
      if (node.name !== 'a:stCxn' && node.name !== 'a:endCxn') continue
      const target = shapes.find((item) => numberOfShape(item.element) === node.attributes['id'])
      if (target === undefined) continue
      for (const id of [target.id, ...target.groups.map(idOfShape)]) {
        if (id !== undefined) targets.add(change.slide + '/' + id + '/position')
      }
    }
  }
  if (targets.size === 0) return base
  return [base[0], ...base.slice(1), ...[...targets].map((path): Touch => ({ uses: placeFrom(path), what: 'format' }))]
}
