import {
  at,
  attribute,
  child,
  childrenOf,
  element,
  mapElements,
  withAttributes,
  textOf,
  type Element,
} from '@office/ooxml'
import { addingPart, type DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { diagramDrawing } from './diagram-drawing.ts'
import {
  diagramColours,
  diagramData,
  diagramLayout,
  diagramLayoutId,
  diagramNamespace,
  diagramStyle,
} from './diagram-model.ts'
import { orderedDiagram, type DiagramTree } from './diagram-tree.ts'
import { seedOf, type ShapeId } from './ids.ts'
import { namespaces, ownId } from './names.ts'
import { keptXml, treePart, withRenamedTargets } from './parts.ts'
import { withPosition, type ShapePosition } from './position.ts'
import { readReference, referenceTo } from './relations.ts'
import { everyShape, treeWith, freeName, numberFor, topOf } from './shape-tree.ts'
import type { SlideEntry } from './slides.ts'
import { path } from './targets.ts'

const drawingType = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing'
const drawingMime = 'application/vnd.ms-office.drawingml.diagramDrawing+xml'
const mime = (kind: string) => 'application/vnd.openxmlformats-officedocument.drawingml.diagram' + kind + '+xml'
const type = (kind: string) => namespaces.r + '/diagram' + kind
function paths(id: ShapeId) {
  const uri = (kind: string) => path('ppt/diagrams/' + kind + '-' + seedOf(id) + '.xml')
  return {
    data: uri('data'),
    layout: uri('layout'),
    style: uri('quickStyle'),
    colors: uri('colors'),
    drawing: uri('drawing'),
  }
}
export function drawingIds(deck: DeckReader, slide: SlideEntry) {
  const used = new Set(deck.part(slide.path)?.relations.map((r) => r.id))
  return (id: ShapeId) => {
    let relation = 'rIdDiagram' + seedOf(id)
    while (used.has(relation)) relation += 'D'
    used.add(relation)
    return relation
  }
}
export function addDiagram(
  deck: DeckReader,
  slide: SlideEntry,
  id: ShapeId,
  name: string | undefined,
  position: ShapePosition,
  tree: DiagramTree,
): readonly DeckChange[] | undefined {
  const before = deck.tree(slide.path)
  const files = paths(id)
  if (Object.values(files).some((p) => deck.part(p) !== undefined)) return undefined
  const relation = drawingIds(deck, slide)(id)
  const frame = element('p:graphicFrame', { [ownId]: id }, [
    element('p:nvGraphicFramePr', {}, [
      element('p:cNvPr', { id: numberFor(id, before), name: name ?? freeName(before, 'Diagram') }),
      element('p:cNvGraphicFramePr', {}, [element('a:graphicFrameLocks', { noGrp: 1 })]),
      element('p:nvPr'),
    ]),
    withPosition(undefined, 'p:xfrm', position),
    element('a:graphic', {}, [
      element('a:graphicData', { uri: diagramNamespace }, [
        element('dgm:relIds', {
          'xmlns:dgm': diagramNamespace,
          'r:dm': referenceTo(type('Data'), files.data),
          'r:lo': referenceTo(type('Layout'), files.layout),
          'r:qs': referenceTo(type('QuickStyle'), files.style),
          'r:cs': referenceTo(type('Colors'), files.colors),
        }),
      ]),
    ]),
  ])
  return [
    addingPart(files.data, treePart(mime('Data'), diagramData(tree, relation))),
    addingPart(files.layout, treePart(mime('Layout'), diagramLayout(tree.layout))),
    addingPart(files.style, treePart(mime('Style'), diagramStyle())),
    addingPart(files.colors, treePart(mime('Colors'), diagramColours())),
    addingPart(files.drawing, treePart(drawingMime, diagramDrawing(tree, position))),
    {
      kind: 'relate',
      path: path(slide.path),
      relation: path(relation),
      type: path(drawingType),
      target: files.drawing,
    },
    { kind: 'addShape', slide: slide.id, after: topOf(before), xml: keptXml(frame) },
  ]
}
function semantic(data: Element, direction: DiagramTree['layout']) {
  const points = childrenOf(child(data, 'dgm:ptLst'), 'dgm:pt')
  const edges = childrenOf(child(data, 'dgm:cxnLst'), 'dgm:cxn').filter(
    (edge) => (attribute(edge, 'type') ?? 'parOf') === 'parOf',
  )
  const doc = points.find((point) => attribute(point, 'type') === 'doc')
  if (
    attribute(doc, 'modelId') !== '0' ||
    attribute(child(doc, 'dgm:prSet'), 'loTypeId') !== diagramLayoutId(direction)
  )
    return undefined
  const rows = points.filter((point) => (attribute(point, 'type') ?? 'node') === 'node')
  if (rows.length > 128 || edges.length !== rows.length) return undefined
  const labels = new Map(rows.map((p) => [attribute(p, 'modelId'), textOf(child(p, 'dgm:t'))]))
  const inputs = edges.map((edge) => {
    const parent = Number(attribute(edge, 'srcId')),
      id = attribute(edge, 'destId')
    const order = Number(attribute(edge, 'srcOrd') ?? 0)
    return { row: { id: Number(id), parent: parent === 0 ? null : parent, text: labels.get(id) ?? '' }, order }
  })
  if (inputs.some((entry) => !Number.isInteger(entry.order) || entry.order < 0)) return undefined
  return orderedDiagram(
    direction,
    inputs.sort((a, b) => a.order - b.order).map((entry) => entry.row),
  )
}
export function diagramParts(deck: DeckReader, slide: SlideEntry, shown: Element) {
  const graphic = at(shown, 'a:graphic', 'a:graphicData')
  if (attribute(graphic, 'uri') !== diagramNamespace) return undefined
  const ids = child(graphic, 'dgm:relIds')
  function bound(name: string, rel: string, kind = rel) {
    const reference = readReference(attribute(ids, 'r:' + name))
    if (
      !reference ||
      reference.external ||
      reference.type !== type(rel) ||
      deck.part(reference.target)?.type !== mime(kind)
    )
      return undefined
    return reference.target
  }
  const data = bound('dm', 'Data'),
    layout = bound('lo', 'Layout')
  if (
    data === undefined ||
    layout === undefined ||
    bound('cs', 'Colors') === undefined ||
    bound('qs', 'QuickStyle', 'Style') === undefined
  )
    return undefined
  const unique = attribute(deck.tree(layout), 'uniqueId')
  const direction =
    unique === diagramLayoutId('down') ? 'down' : unique === diagramLayoutId('right') ? 'right' : undefined
  if (direction === undefined) return undefined
  const model = deck.tree(data)
  if (model?.name !== 'dgm:dataModel') return undefined
  const relation = attribute(at(model, 'dgm:extLst', 'a:ext', 'dsp:dataModelExt'), 'relId')
  const drawing = deck
    .part(slide.path)
    ?.relations.find((r) => !r.external && r.type === drawingType && r.id === relation)?.target
  if (drawing === undefined || relation === undefined || deck.part(drawing)?.type !== drawingMime) return undefined
  const tree = semantic(model, direction)
  return tree === undefined ? undefined : { tree, data, layout, drawing, relation }
}
export function removeDrawings(
  deck: DeckReader,
  slide: SlideEntry,
  removed: readonly Element[],
  left: readonly Element[],
): readonly DeckChange[] {
  const used = new Set(left.map((item) => diagramParts(deck, slide, item)?.relation))
  return removed.flatMap((item): readonly DeckChange[] => {
    const found = diagramParts(deck, slide, item)
    if (!found || used.has(found.relation)) return []
    used.add(found.relation)
    return [{ kind: 'relate', path: path(slide.path), relation: path(found.relation), type: path(drawingType) }]
  })
}

export function diagramCopies(
  source: DeckReader,
  from: SlideEntry,
  shape: Element,
  to: SlideEntry,
  allocate: (id: ShapeId) => string,
) {
  const copies = everyShape(treeWith(shape)).flatMap(({ id, element }) => {
    const parts = diagramParts(source, from, element)
    return parts === undefined ? [] : [{ ...parts, relation: allocate(id) }]
  })
  return {
    drawings: copies.map((copy) => copy.drawing),
    attach: (renamed: ReadonlyMap<string, string>): readonly DeckChange[] =>
      copies.flatMap((copy): readonly DeckChange[] => {
        const tree = source.tree(copy.data),
          model = renamed.get(copy.data),
          drawing = renamed.get(copy.drawing)
        if (!tree || model === undefined || drawing === undefined)
          throw new Error('A copied diagram needs its data and drawing')
        const data = mapElements(withRenamedTargets(tree, renamed), (element) =>
          element.name === 'dsp:dataModelExt' ? withAttributes(element, { relId: copy.relation }) : element,
        )
        return [
          { kind: 'partXml', path: path(model), xml: keptXml(data) },
          {
            kind: 'relate',
            path: path(to.path),
            relation: path(copy.relation),
            type: path(drawingType),
            target: path(drawing),
          },
        ]
      }),
  }
}
