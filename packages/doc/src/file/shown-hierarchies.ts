import { diagramColours, diagramData, diagramDrawing, diagramLayout, diagramStyle } from '@office/draw'
import { attribute, everyElement, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { firstElement } from '../model/tree.ts'
import { boxOfHierarchy, drawingType, storedHierarchy, supportedHierarchy } from '../model/word-hierarchy.ts'
import { relationForAll } from './names-in-copies.ts'

export function shownHierarchies(
  doc: DocReader,
  path: string,
  root: Element,
  put: (path: string, part: Element) => void,
) {
  const visible = new Set(
    [...everyElement(root)].filter((e) => e.name === 'dgm:relIds').map((e) => attribute(e, 'r:dm')),
  )
  const links = new Set<string>()
  const story = doc.tree(path)
  if (story && visible.size > 0) {
    for (const node of everyElement(story)) {
      if (node.name !== 'wp:inline' && node.name !== 'wp:anchor') continue
      const ids = firstElement(node, 'dgm:relIds')
      const dm = attribute(ids, 'r:dm')
      if (!ids || dm === undefined || !visible.has(relationForAll(dm))) continue
      const saved = storedHierarchy(doc, path, ids)
      if (!saved) continue
      const relation = relationForAll(saved.drawing.id)
      links.add(relation)
      const box = boxOfHierarchy(node)
      const model = supportedHierarchy(doc, path, ids, box)
      if (!model) continue
      const { tree } = model
      put(model.data, diagramData(tree, relation))
      put(model.layout, diagramLayout(tree.layout))
      put(model.style, diagramStyle())
      put(model.colours, diagramColours())
      put(model.drawing, diagramDrawing(tree, box))
    }
  }
  return (r: { readonly type: string; readonly id: string }) => r.type !== drawingType || links.has(r.id)
}
