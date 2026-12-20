import { KeptXml } from '@office/core'
import { attribute, child, element, everyElement, mapElements, readXml, withChildren, writeXml, type Element } from '@office/ooxml'
import { digitOf } from '../model/column-width.ts'
import { Grid } from '../model/sheet-grid.ts'
import { isLoose, type Anchor, type Drawing } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { sizeOfDrawing } from './geometry.ts'
import { amount } from './lasting.ts'

const asXml = (tree: Element) => KeptXml.parse(writeXml(tree, false))
const anchor = (d: Drawing) => d.kind === 'kept' && d.kept !== undefined ? readXml(d.kept) : undefined
const item = (e: Element | undefined, name: string) => e === undefined ? undefined : [...everyElement(e)].find((n) => n.name === name)
const number = (d: Drawing) => attribute(item(anchor(d), 'xdr:cNvPr'), 'id')
const solid = (colour: string) => element('a:solidFill', {}, [element('a:srgbClr', { val: colour })])
const shape = (d: Drawing) => child(anchor(d), 'xdr:sp')
function body(text: string): Element {
  return element('xdr:txBody', {}, [
    element('a:bodyPr', { anchor: 'ctr', wrap: 'square' }), element('a:lstStyle'),
    ...text.split('\n').map((line) => element('a:p', {}, [element('a:pPr', { algn: 'ctr' }), element('a:r', {}, [element('a:rPr', { sz: 1200 }, [solid('173659')]), element('a:t', {}, [line])])])),
  ])
}
export function changeText(d: Drawing, text: string): Drawing {
  const tree = anchor(d)
  if (tree === undefined) return d
  return { ...d, kept: asXml(mapElements(tree, (e) => {
    if (e.name !== 'xdr:sp') return e
    const tail = child(e, 'xdr:extLst')
    return withChildren(e, [...e.children.filter((c) => typeof c === 'string' || c.name !== 'xdr:txBody' && c.name !== 'xdr:extLst'), body(text), ...tail === undefined ? [] : [tail]])
  })) }
}
function nonVisual(sheet: SheetReader, name: string): Element {
  const used = new Set<string>()
  for (const d of sheet.parts.drawings) if (d.kept !== undefined) for (const e of everyElement(readXml(d.kept))) {
    if (e.name === 'xdr:cNvPr') used.add(attribute(e, 'id') ?? '')
  }
  let id = 2
  while (used.has(String(id))) id++
  return element('xdr:cNvPr', { id, name })
}
export function ownShape(sheet: SheetReader, d: Drawing, name: Drawing['name']): Drawing {
  const tree = anchor(d)
  if (tree === undefined) return d
  const own = nonVisual(sheet, name)
  return { ...d, name, kept: asXml(mapElements(tree, (e) => e.name === 'xdr:cNvPr' ? own : e)) }
}
const preset = (prst: string) => element('a:prstGeom', { prst }, [element('a:avLst')])
export function shapeXml(sheet: SheetReader, name: string, kind: string, text: string): KeptXml {
  return asXml(element('xdr:oneCellAnchor', {}, [element('xdr:sp', {}, [
    element('xdr:nvSpPr', {}, [nonVisual(sheet, name), element('xdr:cNvSpPr')]),
    element('xdr:spPr', {}, [preset(kind), solid('E7F1FC'), element('a:ln', { w: 12700 }, [solid('32659B')])]), body(text),
  ]), element('xdr:clientData')]))
}
function site(d: Drawing, side: 'left' | 'right') {
  const kind = attribute(item(shape(d), 'a:prstGeom'), 'prst')
  if (kind === undefined || !['rect', 'roundRect', 'ellipse', 'diamond'].includes(kind)) return undefined
  return (side === 'right' ? 3 : 1) * (kind === 'ellipse' ? 2 : 1)
}
function lineBetween(book: WorkbookReader, sheet: SheetReader, start: Drawing, end: Drawing) {
  const grid = new Grid(sheet, digitOf(book.style(0).font))
  const port = (d: Drawing, right: boolean) => {
    const point = grid.pointOf(d.anchor.from, isLoose(d.anchor)), size = sizeOfDrawing(book, sheet, d)
    return point === undefined ? undefined : { x: point.x + (right ? size.width : 0), y: point.y + Math.round(size.height / 2) }
  }
  const a = port(start, true), b = port(end, false)
  if (a === undefined || b === undefined) return undefined
  const x = Math.min(a.x, b.x), y = Math.min(a.y, b.y), from = grid.cornerAt({ x, y })
  if (from === undefined) return undefined
  const width = amount(Math.abs(a.x - b.x)), height = amount(Math.abs(a.y - b.y))
  const anchor: Anchor = { from, width, height, follows: 'place' }
  const transform = element('a:xfrm', { flipH: b.x < a.x, flipV: b.y < a.y }, [element('a:off', { x, y }), element('a:ext', { cx: width, cy: height })])
  return { anchor, transform }
}
export function connector(book: WorkbookReader, sheet: SheetReader, name: string, start: Drawing, end: Drawing) {
  const a = number(start), b = number(end), i = site(start, 'right'), j = site(end, 'left')
  if (a === undefined || b === undefined || i === undefined || j === undefined || a === b) return undefined
  const line = lineBetween(book, sheet, start, end)
  if (line === undefined) return undefined
  const kept = asXml(element('xdr:oneCellAnchor', {}, [element('xdr:cxnSp', {}, [
    element('xdr:nvCxnSpPr', {}, [nonVisual(sheet, name), element('xdr:cNvCxnSpPr', {}, [element('a:stCxn', { id: a, idx: i }), element('a:endCxn', { id: b, idx: j })])]),
    element('xdr:spPr', {}, [line.transform, preset('straightConnector1'), element('a:ln', { w: 19050 }, [solid('32659B'), element('a:tailEnd', { type: 'triangle' })])]),
  ]), element('xdr:clientData')]))
  return { anchor: line.anchor, kept }
}
export function attached(book: WorkbookReader, sheet: SheetReader, drawings: readonly Drawing[], moved: Drawing): readonly Drawing[] {
  const id = number(moved)
  if (id === undefined || shape(moved) === undefined) return drawings
  return drawings.map((d) => {
    const tree = anchor(d), link = child(tree, 'xdr:cxnSp')
    if (tree === undefined || attribute(item(link, 'a:prstGeom'), 'prst') !== 'straightConnector1') return d
    const a = item(link, 'a:stCxn'), b = item(link, 'a:endCxn')
    const first = attribute(a, 'id'), last = attribute(b, 'id')
    if (first === undefined || last === undefined || first !== id && last !== id) return d
    const start = drawings.find((p) => number(p) === first), end = drawings.find((p) => number(p) === last)
    if (start === undefined || end === undefined || attribute(a, 'idx') !== String(site(start, 'right')) || attribute(b, 'idx') !== String(site(end, 'left'))) return d
    const line = lineBetween(book, sheet, start, end)
    return line === undefined ? d : { ...d, anchor: line.anchor, kept: asXml(mapElements(tree, (e) => e.name === 'a:xfrm' ? line.transform : e)) }
  })
}
export function withoutShapes(drawings: readonly Drawing[], gone: ReadonlySet<string>): readonly Drawing[] {
  const removed = new Set(drawings.flatMap((d) => gone.has(d.id) ? number(d) ?? [] : []))
  return drawings.filter((d) => !gone.has(d.id)).map((d) => {
    if (removed.size === 0) return d
    const tree = anchor(d)
    if (tree === undefined || child(tree, 'xdr:cxnSp') === undefined) return d
    const drop = (c: Element | string) => typeof c !== 'string' && (c.name === 'a:stCxn' || c.name === 'a:endCxn') && removed.has(attribute(c, 'id') ?? '')
    return { ...d, kept: asXml(mapElements(tree, (e) => e.name === 'xdr:cNvCxnSpPr' ? withChildren(e, e.children.filter((c) => !drop(c))) : e)) }
  })
}
