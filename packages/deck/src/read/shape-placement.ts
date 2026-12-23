import type { Element } from '@office/ooxml'
import { anchorOf } from '../model/address.ts'
import type { ShapePosition } from '../model/position.ts'
import { idOfShape, shapeElements, treeRoot } from '../model/shape-tree.ts'
import type { ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'

export function shapePlacement(slide: SlideEntry, tree: Element, shape: ShapeView, frame: ShapePosition) {
  const address = (element: Element) => {
    const id = idOfShape(element)
    return id === undefined ? [] : [anchorOf({ slide, shape: { id } })]
  }
  const siblings = shapeElements(shape.groups.at(-1) ?? treeRoot(tree))
  const depth = siblings.findIndex((element) => idOfShape(element) === shape.id)
  return {
    frame,
    depth,
    groups: shape.groups.flatMap(address),
    ...(shape.kind === 'group' ? { members: shapeElements(shape.element).flatMap(address) } : {}),
  }
}
