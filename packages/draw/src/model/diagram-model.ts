import { attribute, child, childrenOf, textOf, element, type Element } from '@office/ooxml'
import { branchId, diagramDrawingNamespace, diagramWords, presentationId } from './diagram-drawing.ts'
import { orderedDiagram, type DiagramTree } from './diagram-tree.ts'

export const diagramNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
const declarations = {
  'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
  'xmlns:dgm': diagramNamespace,
} as const
const family = 'urn:agent-office:diagram:'
export const diagramLayoutId = (direction: DiagramTree['layout']) => family + direction
const style = family + 'flat'
const colours = family + 'accent'
const tag = (name: string, val: string) => element('dgm:' + name, { val })
const title = (val: string) => [tag('title', val), tag('desc', val)]
const scheme = (val: string) => element('a:schemeClr', { val })
const labels = ['Item', 'Branch'] as const
export function diagramStyle() {
  return element('dgm:styleDef', { ...declarations, uniqueId: style }, [
    ...title('Flat hierarchy'),
    ...labels.map((name) =>
      element('dgm:styleLbl', { name }, [
        element('dgm:style', {}, [
          element('a:lnRef', { idx: 1 }, [scheme('accent1')]),
          element('a:fillRef', { idx: 1 }, [scheme('accent1')]),
          element('a:effectRef', { idx: 0 }, [scheme('accent1')]),
          element('a:fontRef', { idx: 'minor' }, [scheme('lt1')]),
        ]),
      ]),
    ),
  ])
}
export function diagramColours() {
  return element('dgm:colorsDef', { ...declarations, uniqueId: colours }, [
    ...title('Theme accent'),
    ...labels.map((name) =>
      element('dgm:styleLbl', { name }, [
        element('dgm:fillClrLst', {}, [scheme('accent1')]),
        element('dgm:linClrLst', {}, [scheme('accent1')]),
        element('dgm:txFillClrLst', {}, [scheme('lt1')]),
      ]),
    ),
  ])
}
export function diagramLayout(layout: DiagramTree['layout']) {
  const down = layout === 'down'
  const direction = down ? 'tCtrCh' : 'lCtrCh'
  return element('dgm:layoutDef', { ...declarations, uniqueId: diagramLayoutId(layout) }, [
    ...title(down ? 'Vertical hierarchy' : 'Horizontal hierarchy'),
    element('dgm:layoutNode', { name: 'Root' }, [
      element('dgm:alg', { type: 'hierRoot' }, [element('dgm:param', { type: 'hierAlign', val: direction })]),
      element('dgm:shape'),
      element('dgm:presOf'),
      element('dgm:forEach', { name: 'Children', axis: 'ch', ptType: 'node' }, [
        element('dgm:layoutNode', { name: 'Item', styleLbl: 'Item' }, [
          element('dgm:alg', { type: 'hierChild' }, [
            element('dgm:param', { type: 'linDir', val: down ? 'fromL' : 'fromT' }),
          ]),
          element('dgm:shape', { type: 'rect' }),
          element('dgm:presOf'),
          element('dgm:forEach', { ref: 'Children' }),
        ]),
      ]),
    ]),
  ])
}
export function diagramData(tree: DiagramTree, relation: string) {
  const points: Element[] = [],
    edges: Element[] = []
  const ordinals = new Map<number, number>()
  const point = (modelId: number, type: string, props: Element, label?: string, cxnId?: number) => {
    points.push(
      element('dgm:pt', { modelId, type, cxnId }, [
        props,
        element('dgm:spPr'),
        ...(label === undefined ? [] : [element('dgm:t', {}, diagramWords(label))]),
      ]),
    )
  }
  const semantic = (id: number, label?: string) => {
    point(
      id,
      id === 0 ? 'doc' : 'node',
      element(
        'dgm:prSet',
        id === 0 ? { loTypeId: diagramLayoutId(tree.layout), qsTypeId: style, csTypeId: colours } : {},
      ),
      label,
    )
    point(
      presentationId(id),
      'pres',
      element('dgm:prSet', {
        presAssocID: id,
        presName: id === 0 ? 'Root' : 'Item',
        presStyleLbl: id === 0 ? undefined : 'Item',
      }),
    )
    edges.push(
      element('dgm:cxn', {
        modelId: 6_000_000 + id,
        type: 'presOf',
        srcId: id,
        destId: presentationId(id),
        srcOrd: 0,
        destOrd: 0,
      }),
    )
  }
  semantic(0)
  for (const row of tree.nodes) {
    semantic(row.id, row.text)
    const parent = row.parent ?? 0,
      ord = ordinals.get(parent) ?? 0
    ordinals.set(parent, ord + 1)
    const connection = 8_000_000 + row.id,
      parTransId = 10_000_000 + row.id,
      sibTransId = 12_000_000 + row.id
    point(parTransId, 'parTrans', element('dgm:prSet'), undefined, connection)
    point(sibTransId, 'sibTrans', element('dgm:prSet'), undefined, connection)
    edges.push(
      element('dgm:cxn', {
        modelId: connection,
        type: 'parOf',
        srcId: parent,
        destId: row.id,
        srcOrd: ord,
        destOrd: 0,
        parTransId,
        sibTransId,
      }),
    )
    edges.push(
      element('dgm:cxn', {
        modelId: 14_000_000 + row.id,
        type: 'presParOf',
        srcId: presentationId(parent),
        destId: presentationId(row.id),
        srcOrd: ord,
        destOrd: 0,
      }),
    )
    if (parent !== 0) {
      point(
        branchId(row.id),
        'pres',
        element('dgm:prSet', { presAssocID: parTransId, presName: 'Branch', presStyleLbl: 'Branch' }),
      )
      edges.push(
        element('dgm:cxn', {
          modelId: 16_000_000 + row.id,
          type: 'presOf',
          srcId: parTransId,
          destId: branchId(row.id),
          srcOrd: 0,
          destOrd: 0,
        }),
      )
    }
  }
  return element('dgm:dataModel', { ...declarations, 'xmlns:dsp': diagramDrawingNamespace }, [
    element('dgm:ptLst', {}, points),
    element('dgm:cxnLst', {}, edges),
    element('dgm:bg'),
    element('dgm:whole'),
    element('dgm:extLst', {}, [
      element('a:ext', { uri: diagramDrawingNamespace }, [
        element('dsp:dataModelExt', { relId: relation, minVer: diagramNamespace }),
      ]),
    ]),
  ])
}

export function diagramHierarchy(data: Element, direction: DiagramTree['layout']) {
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
