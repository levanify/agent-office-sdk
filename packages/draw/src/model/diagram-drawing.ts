import { element, type Element } from '@office/ooxml'
import type { DiagramTree } from './diagram-tree.ts'
import type { Frame } from './drawing.ts'
const units = (points: number) => Math.round(points * 12_700)

export const diagramDrawingNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram'
export const presentationId = (id: number) => 2_000_000 + id
const colour = (val: string) => element('a:solidFill', {}, [element('a:schemeClr', { val })])
export function diagramWords(label: string, size?: number): readonly Element[] {
  const visible = size !== undefined
  return [
    element('a:bodyPr', visible ? { anchor: 'ctr', lIns: 0, rIns: 0, tIns: 0, bIns: 0 } : {}),
    element('a:lstStyle'),
    element('a:p', {}, [
      ...(visible ? [element('a:pPr', { algn: 'ctr' })] : []),
      element('a:r', {}, [
        element('a:rPr', visible ? { sz: Math.round(size * 100) } : {}, visible ? [colour('lt1')] : []),
        element('a:t', {}, [label]),
      ]),
    ]),
  ]
}
function drawnItem(modelId: number, id: number, box: Frame, text?: string, flipV = false) {
  const branch = text === undefined
  const size = Math.max(1, Math.min(18, box.height * 0.5, (box.width / Math.max(1, text?.length ?? 0)) * 1.5))
  return element('dsp:sp', { modelId }, [
    element('dsp:nvSpPr', {}, [
      element('dsp:cNvPr', { id, name: (branch ? 'Branch ' : 'Item ') + id }),
      element('dsp:cNvSpPr'),
    ]),
    element('dsp:spPr', {}, [
      element('a:xfrm', { flipV: flipV ? 1 : undefined }, [
        element('a:off', { x: units(box.x), y: units(box.y) }),
        element('a:ext', { cx: units(box.width), cy: units(box.height) }),
      ]),
      element('a:prstGeom', { prst: branch ? 'line' : 'rect' }, [element('a:avLst')]),
      branch ? element('a:noFill') : colour('accent1'),
      element('a:ln', { w: 19050 }, [branch ? colour('accent1') : element('a:noFill')]),
    ]),
    ...(text === undefined ? [] : [element('dsp:txBody', {}, diagramWords(text, size))]),
  ])
}
export function diagramDrawing(tree: DiagramTree, frame: Pick<Frame, 'width' | 'height'>) {
  const locations = new Map<number, { readonly level: number; readonly offset: number }>()
  let leaves = 0,
    levels = 0
  function visit(parent: number | null, level: number) {
    for (const row of tree.nodes)
      if (row.parent === parent) {
        const start = leaves
        visit(row.id, level + 1)
        if (start === leaves) leaves++
        locations.set(row.id, { level, offset: (start + leaves) / 2 })
        levels = Math.max(levels, level + 1)
      }
  }
  visit(null, 0)
  const down = tree.layout === 'down'
  const cellWidth = frame.width / (down ? leaves : levels)
  const cellHeight = frame.height / (down ? levels : leaves)
  const width = cellWidth * 0.78,
    height = cellHeight * 0.65
  const centre = (id: number) => {
    const loc = locations.get(id)
    if (!loc) throw new Error('Missing diagram item')
    return {
      x: (down ? loc.offset : loc.level + 0.5) * cellWidth,
      y: (down ? loc.level + 0.5 : loc.offset) * cellHeight,
    }
  }
  const branches: Element[] = [],
    items: Element[] = []
  for (const row of tree.nodes) {
    const { x, y } = centre(row.id)
    items.push(
      drawnItem(
        presentationId(row.id),
        2 + items.length,
        { x: x - width / 2, y: y - height / 2, width, height },
        row.text,
      ),
    )
    if (row.parent === null) continue
    const from = centre(row.parent)
    branches.push(
      drawnItem(
        branchId(row.id),
        2 + tree.nodes.length + branches.length,
        { x: Math.min(x, from.x), y: Math.min(y, from.y), width: Math.abs(x - from.x), height: Math.abs(y - from.y) },
        undefined,
        (x - from.x) * (y - from.y) < 0,
      ),
    )
  }
  return element(
    'dsp:drawing',
    { 'xmlns:dsp': diagramDrawingNamespace, 'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main' },
    [
      element('dsp:spTree', {}, [
        element('dsp:nvGrpSpPr', {}, [element('dsp:cNvPr', { id: 1, name: '' }), element('dsp:cNvGrpSpPr')]),
        element('dsp:grpSpPr'),
        ...branches,
        ...items,
      ]),
    ],
  )
}
export const branchId = (id: number) => 4_000_000 + id
