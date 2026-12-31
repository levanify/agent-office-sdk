import { Schema } from 'effect'
import { isRefusal, UserText } from '@office/core'
import {
  diagramNamespace,
  diagramDrawing,
  diagramData,
  diagramLayout,
  diagramColours,
  diagramStyle,
  diagramHierarchy,
  diagramLayoutId,
  isHiddenObject,
  type DiagramTree,
} from '@office/draw'
import {
  at,
  attribute,
  canonicalXml,
  child,
  element,
  everyElement,
  numberAt,
  readXml,
  textOfBytes,
  type Element,
} from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { PartPath } from './ids.ts'
import type { Making } from './making.ts'
import { namespaces, type Part } from './parts.ts'
import { emu } from './picture-drawing.ts'
import { drawingAt, type Box, type PictureThere } from './picture-tree.ts'
import { keptXml } from './steps.ts'
import { emuPerPoint, firstElement, sameTree } from './tree.ts'

export const drawingType = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing'
export const graphType = namespaces.r + '/diagramData'
const drawingMime = 'application/vnd.ms-office.drawingml.diagramDrawing+xml'
const mime = (name: string) => 'application/vnd.openxmlformats-officedocument.drawingml.diagram' + name + '+xml'
export const diagramXml = (part: Part | undefined) =>
  part?.content.kind === 'bytes' ? readXml(canonicalXml(textOfBytes(part.content.bytes))) : part?.content.tree
export const drawingId = (data: Element | undefined) =>
  attribute(at(data, 'dgm:extLst', 'a:ext', 'dsp:dataModelExt'), 'relId')
function bound(doc: DocReader, path: string, id: string | undefined, type: string, kind: string) {
  const rel = doc.relation(path, id)
  if (!rel || rel.external || rel.type !== type) return undefined
  const part = doc.part(rel.target)
  if (part?.type !== kind) return undefined
  const xml = diagramXml(part)
  return xml && { id: rel.id, path: rel.target, xml, relations: part.relations }
}
export function storedHierarchy(doc: DocReader, path: string, ids: Element) {
  const data = bound(doc, path, attribute(ids, 'r:dm'), graphType, mime('Data'))
  if (!data || data.xml.name !== 'dgm:dataModel') return undefined
  const drawing = bound(doc, path, drawingId(data.xml), drawingType, drawingMime)
  return drawing?.xml.name === 'dsp:drawing' ? { data, drawing } : undefined
}
export function editableHierarchy(doc: DocReader, target: PictureThere) {
  const ids = firstElement(target.drawing, 'dgm:relIds'),
    path = doc.storyOf(target.id)?.path
  if (!ids || path === undefined || isHiddenObject(target.drawing)) return undefined
  return supportedHierarchy(doc, path, ids, target.box)
}
export function supportedHierarchy(doc: DocReader, path: string, ids: Element, box: Box) {
  const saved = storedHierarchy(doc, path, ids)
  if (!saved) return undefined
  const { data, drawing } = saved
  const link = (key: string, name: string, kind = name) =>
    bound(doc, path, attribute(ids, 'r:' + key), namespaces.r + '/diagram' + name, mime(kind))
  const layout = link('lo', 'Layout'),
    style = link('qs', 'QuickStyle', 'Style'),
    colours = link('cs', 'Colors')
  if (!layout || !style || !colours) return undefined
  const unique = attribute(layout.xml, 'uniqueId')
  const direction =
    unique === diagramLayoutId('down') ? 'down' : unique === diagramLayoutId('right') ? 'right' : undefined
  if (direction === undefined) return undefined
  const tree = diagramHierarchy(data.xml, direction)
  if (
    !tree ||
    !sameTree(data.xml, diagramData(tree, drawing.id)) ||
    !sameTree(layout.xml, diagramLayout(direction)) ||
    !sameTree(drawing.xml, diagramDrawing(tree, box))
  )
    return undefined
  if (!sameTree(style.xml, diagramStyle()) || !sameTree(colours.xml, diagramColours())) return undefined
  if ([data, drawing, layout, style, colours].some((p) => p.relations.length !== 0)) return undefined
  return {
    tree,
    data: data.path,
    layout: layout.path,
    drawing: drawing.path,
    style: style.path,
    colours: colours.path,
    relation: drawing.id,
  }
}
export function diagramDetails(doc: DocReader, address: string) {
  const target = drawingAt(doc, address)
  return isRefusal(target) ? undefined : editableHierarchy(doc, target)?.tree
}
function put(making: Making, path: string, type: string, xml: Element) {
  making.before({
    kind: 'part',
    path: Schema.decodeUnknownSync(PartPath)(path),
    part: { type: Schema.decodeUnknownSync(UserText)(type), relations: [], xml: keptXml(xml) },
  })
}
export function saveHierarchy(
  making: Making,
  model: NonNullable<ReturnType<typeof editableHierarchy>>,
  tree: DiagramTree,
  box: Box,
) {
  put(making, model.data, mime('Data'), diagramData(tree, model.relation))
  put(making, model.drawing, drawingMime, diagramDrawing(tree, box))
  if (model.tree.layout !== tree.layout) put(making, model.layout, mime('Layout'), diagramLayout(tree.layout))
}
export function hierarchyRun(making: Making, tree: DiagramTree, box: Box) {
  const number = making.number()
  const make = (kind: string, type: string, rel: string, xml: Element) => {
    const path = 'word/diagrams/' + kind + '-' + number + '.xml'
    if (making.doc.part(path)) return undefined
    put(making, path, type, xml)
    return making.relate(rel, path, false)
  }
  const drawing = make('drawing', drawingMime, drawingType, diagramDrawing(tree, box))
  if (drawing === undefined) return undefined
  const dm = make('data', mime('Data'), graphType, diagramData(tree, drawing))
  const lo = make('layout', mime('Layout'), namespaces.r + '/diagramLayout', diagramLayout(tree.layout))
  const qs = make('quickStyle', mime('Style'), namespaces.r + '/diagramQuickStyle', diagramStyle())
  const cs = make('colors', mime('Colors'), namespaces.r + '/diagramColors', diagramColours())
  if (dm === undefined || lo === undefined || qs === undefined || cs === undefined) return undefined
  const ids = element('dgm:relIds', { 'xmlns:dgm': diagramNamespace, 'r:dm': dm, 'r:lo': lo, 'r:qs': qs, 'r:cs': cs })
  const frame = element('wp:inline', {}, [
    element('wp:extent', { cx: emu(box.width), cy: emu(box.height) }),
    element('wp:docPr', { id: number, name: 'Hierarchy', descr: 'Word hierarchy' }),
    element('wp:cNvGraphicFramePr'),
    element('a:graphic', {}, [element('a:graphicData', { uri: diagramNamespace }, [ids])]),
  ])
  return element('w:r', {}, [element('w:drawing', {}, [frame])])
}

export function boxOfHierarchy(frame: Element) {
  const extent = child(frame, 'wp:extent')
  return { width: (numberAt(extent, 'cx') ?? 0) / emuPerPoint, height: (numberAt(extent, 'cy') ?? 0) / emuPerPoint }
}
export function hasForeignHierarchy(doc: DocReader) {
  for (const story of doc.stories) {
    const matched = new Set<Element>()
    for (const node of everyElement(story.container)) {
      if (node.name === 'wp:inline' || node.name === 'wp:anchor') {
        const ids = firstElement(node, 'dgm:relIds')
        if (ids && supportedHierarchy(doc, story.path, ids, boxOfHierarchy(node))) matched.add(ids)
      }
      if (node.name === 'dgm:relIds' && !matched.has(node)) return true
    }
  }
  return false
}
