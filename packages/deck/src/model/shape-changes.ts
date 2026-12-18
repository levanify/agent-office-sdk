import { elementsOf, type Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { ShapeId, SlideId } from './ids.ts'
import { keptXml } from './parts.ts'
import { withChangedText } from './read-body.ts'
import { readPiece, shapePieces } from './pieces.ts'
import { idOfShape, shapeElements, treeRoot } from './shape-tree.ts'

export function pieceChange(slide: SlideId, shape: ShapeId, piece: (typeof shapePieces)[number], ...given: readonly (Element | undefined)[]): DeckChange {
  return { kind: 'shapePiece', slide, shape, piece, xml: keptXml({ name: 'piece', attributes: {}, children: given.flatMap((e) => (e === undefined ? [] : [piece === 'text' ? withChangedText(e) : e])) }) }
}
export function shapeChanges(slide: SlideId, before: Element, after: Element): readonly DeckChange[] {
  const was = new Map(shapeElements(treeRoot(before)).map((s) => [idOfShape(s), s])), next = shapeElements(treeRoot(after)), stays = new Set(next.map(idOfShape)), changes: DeckChange[] = []
  for (const id of was.keys()) if (id !== undefined && !stays.has(id)) changes.push({ kind: 'removeShape', slide, shape: id })
  let last: ShapeId | undefined
  for (const shape of next) {
    const id = idOfShape(shape), old = was.get(id)
    if (id === undefined) continue
    if (old === undefined) changes.push({ kind: 'addShape', slide, after: last, xml: keptXml(shape) })
    else if (old !== shape) changes.push(pieceChange(slide, id, 'about', ...elementsOf(readPiece(shape, 'about'))))
    last = id
  }
  return changes
}
