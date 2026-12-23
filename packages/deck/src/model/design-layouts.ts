import { child, elementsOf, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { placeholderLike, placeholderType } from './inherit.ts'
import { positionIn, transformOf } from './position.ts'
import { targetIn } from './relations.ts'
import { idOfShape, numberOfShape, shapeElements, treeRoot } from './shape-tree.ts'
import { placeholderOf } from './shapes.ts'

export interface DesignLayout {
  readonly id: number
  readonly name: string
  readonly path: string
  readonly master: string
  readonly masterId: number
  readonly masterName: string
}

export function designLayouts(deck: DeckReader): readonly DesignLayout[] {
  const list = child(deck.tree(deck.main), 'p:sldMasterIdLst')
  if (list === undefined) return []
  return elementsOf(list).flatMap((item) => {
    const master = targetIn(item)
    if (master === undefined) return []
    const tree = deck.tree(master),
      choices = child(tree, 'p:sldLayoutIdLst')
    if (choices === undefined) return []
    const masterName = child(tree, 'p:cSld')?.attributes['name'] ?? ''
    const masterId = Number(item.attributes['id'])
    return elementsOf(choices).flatMap((entry) => {
      const path = targetIn(entry)
      if (path === undefined) return []
      const name = child(deck.tree(path), 'p:cSld')?.attributes['name'] ?? ''
      return [{ id: Number(entry.attributes['id']), name, path, master, masterId, masterName }]
    })
  })
}

export function placeholdersOn(tree: Element | undefined) {
  return shapeElements(treeRoot(tree)).flatMap((shape) => {
    const ph = placeholderOf(shape)
    if (ph === undefined) return []
    return [
      {
        shape,
        ph,
        id: Number(numberOfShape(shape)),
        type: placeholderType(ph),
        index: Number(ph.attributes['idx'] ?? 0),
      },
    ]
  })
}
function slots(tree: Element | undefined, parent?: Element) {
  return placeholdersOn(tree).map(({ shape, ph, id, type, index }) => {
    const base = parent === undefined ? undefined : placeholderLike(parent, ph, false)
    const position = positionIn({ shapes: base === undefined ? [shape] : [shape, base], type })
    return { id, type, index, position, local: transformOf(shape) !== undefined }
  })
}
export function designInfo(deck: DeckReader, layout: DesignLayout) {
  const tree = deck.tree(layout.path),
    master = deck.tree(layout.master)
  const slides = deck.slides.flatMap((entry, i) => {
    if (deck.related(entry.path, 'slideLayout') !== layout.path) return []
    const placeholders = placeholdersOn(deck.tree(entry.path)).map(({ shape, ph, type }) => {
      const target = placeholderLike(tree, ph, true)
      return {
        shape: idOfShape(shape),
        type,
        placeholder: target === undefined ? undefined : Number(numberOfShape(target)),
        local: transformOf(shape) !== undefined,
      }
    })
    return [{ slide: entry.id, place: 'Slide ' + String(i + 1), placeholders }]
  })
  return {
    id: layout.id,
    name: layout.name,
    master: { id: layout.masterId, name: layout.masterName, placeholders: slots(master) },
    placeholders: slots(tree, master),
    slides,
  }
}
