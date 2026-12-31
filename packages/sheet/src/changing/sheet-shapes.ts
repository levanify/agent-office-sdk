import { Schema } from 'effect'
import { KeptXml } from '@office/core'
import { geometryIn } from '@office/draw'
import {
  attribute,
  child,
  element,
  elementsOf,
  everyElement,
  mapElements,
  readXml,
  withChildren,
  writeXml,
  type Element,
} from '@office/ooxml'
import { digitOf } from '../model/column-width.ts'
import { Grid } from '../model/sheet-grid.ts'
import { isLoose, type Anchor, type Drawing } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { sizeOfDrawing } from './geometry.ts'
import { amount } from './lasting.ts'
import { dressed, isLineKind, kindOf, solid, type ShapeLook } from './shape-look.ts'
import { routeBetween, routes, type Port, type Route, type Side } from './shape-routes.ts'

const asXml = (tree: Element) => Schema.decodeUnknownSync(KeptXml)(writeXml(tree, false))
const anchor = (d: Drawing) => (d.kind === 'kept' && d.kept !== undefined ? readXml(d.kept) : undefined)
const item = (e: Element | undefined, name: string) =>
  e === undefined ? undefined : [...everyElement(e)].find((n) => n.name === name)
const number = (d: Drawing) => attribute(item(anchor(d), 'xdr:cNvPr'), 'id')
const shape = (d: Drawing) => child(anchor(d), 'xdr:sp')
function body(text: string): Element {
  return element('xdr:txBody', {}, [
    element('a:bodyPr', { anchor: 'ctr', wrap: 'square' }),
    element('a:lstStyle'),
    ...text
      .split('\n')
      .map((line) =>
        element('a:p', {}, [
          element('a:pPr', { algn: 'ctr' }),
          element('a:r', {}, [element('a:rPr', { sz: 1200 }, [solid('#173659')]), element('a:t', {}, [line])]),
        ]),
      ),
  ])
}
function sameWords(was: Element, text: string): Element {
  const first = child(was, 'a:p'),
    paragraph = child(first, 'a:pPr'),
    run = child(child(first, 'a:r'), 'a:rPr') ?? child(first, 'a:endParaRPr')
  return withChildren(was, [
    ...elementsOf(was).filter((e) => e.name !== 'a:p'),
    ...text
      .split('\n')
      .map((line) =>
        element('a:p', {}, [
          ...(paragraph === undefined ? [] : [paragraph]),
          element('a:r', {}, [...(run === undefined ? [] : [{ ...run, name: 'a:rPr' }]), element('a:t', {}, [line])]),
        ]),
      ),
  ])
}
export const isLine = (d: Drawing): boolean => child(anchor(d), 'xdr:cxnSp') !== undefined
export const isShape = (d: Drawing): boolean => shape(d) !== undefined || isLine(d)
export function changeText(d: Drawing, text: string): Drawing {
  const tree = anchor(d)
  if (tree === undefined) return d
  return {
    ...d,
    kept: asXml(
      mapElements(tree, (e) => {
        if (e.name !== 'xdr:sp') return e
        const tail = child(e, 'xdr:extLst'),
          was = child(e, 'xdr:txBody')
        return withChildren(e, [
          ...e.children.filter((c) => typeof c === 'string' || (c.name !== 'xdr:txBody' && c.name !== 'xdr:extLst')),
          was === undefined ? body(text) : sameWords(was, text),
          ...(tail === undefined ? [] : [tail]),
        ])
      }),
    ),
  }
}
function nonVisual(sheet: SheetReader, name: string): Element {
  const used = new Set<string>()
  for (const d of sheet.parts.drawings)
    if (d.kept !== undefined)
      for (const e of everyElement(readXml(d.kept))) {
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
  return { ...d, name, kept: asXml(mapElements(tree, (e) => (e.name === 'xdr:cNvPr' ? own : e))) }
}
const preset = (prst: string) => element('a:prstGeom', { prst }, [element('a:avLst')])
const looked = (tree: Element, look: ShapeLook | undefined): Element =>
  look === undefined
    ? tree
    : mapElements(tree, (e) => (e.name === 'xdr:sp' || e.name === 'xdr:cxnSp' ? dressed(e, look) : e))
export function changeLook(d: Drawing, look: ShapeLook): Drawing {
  const tree = anchor(d)
  return tree === undefined ? d : { ...d, kept: asXml(looked(tree, look)) }
}
export function shapeXml(
  sheet: SheetReader,
  name: string,
  kind: string,
  text: string,
  look: ShapeLook | undefined,
): KeptXml {
  const line = text === '' && isLineKind(kind)
  const shape = line
    ? element('xdr:cxnSp', {}, [
        element('xdr:nvCxnSpPr', {}, [nonVisual(sheet, name), element('xdr:cNvCxnSpPr')]),
        element('xdr:spPr', {}, [preset(kind), element('a:ln', { w: 19050 }, [solid('#32659B')])]),
      ])
    : element('xdr:sp', {}, [
        element('xdr:nvSpPr', {}, [nonVisual(sheet, name), element('xdr:cNvSpPr')]),
        element('xdr:spPr', {}, [preset(kind), solid('#E7F1FC'), element('a:ln', { w: 12700 }, [solid('#32659B')])]),
        body(text),
      ])
  return asXml(looked(element('xdr:oneCellAnchor', {}, [shape, element('xdr:clientData')]), look))
}
const facing = { right: 0, bottom: 90, left: 180, top: 270 } as const
const sideAt = (angle: number): Side => {
  const turned = (((Math.round(angle / 90) * 90) % 360) + 360) % 360
  return turned === 0 ? 'right' : turned === 90 ? 'bottom' : turned === 180 ? 'left' : 'top'
}
function sitesOf(book: WorkbookReader, sheet: SheetReader, d: Drawing) {
  const size = sizeOfDrawing(book, sheet, d),
    look = child(shape(d), 'xdr:spPr')
  return look === undefined ? [] : (geometryIn(look, size.width, size.height)?.connections ?? [])
}
function portAt(book: WorkbookReader, sheet: SheetReader, d: Drawing, index: number): Port | undefined {
  const site = sitesOf(book, sheet, d)[index],
    point = new Grid(sheet, digitOf(book.style(0).font)).pointOf(d.anchor.from, isLoose(d.anchor))
  return point === undefined || site === undefined
    ? undefined
    : { x: Math.round(point.x + site.x), y: Math.round(point.y + site.y), side: sideAt(site.angle) }
}
interface Ends {
  readonly start: Drawing
  readonly end: Drawing
  readonly from: number
  readonly to: number
}
function lineBetween(book: WorkbookReader, sheet: SheetReader, route: Route, { start, end, from: i, to: j }: Ends) {
  const a = portAt(book, sheet, start, i),
    b = portAt(book, sheet, end, j)
  if (a === undefined || b === undefined) return undefined
  const path = routeBetween(route, a, b),
    from = new Grid(sheet, digitOf(book.style(0).font)).cornerAt({ x: path.x, y: path.y })
  if (from === undefined) return undefined
  const way: Anchor = { from, width: amount(path.width), height: amount(path.height), follows: 'place' }
  const bend = path.bend === undefined ? [] : [element('a:gd', { name: 'adj1', fmla: `val ${path.bend}` })]
  return {
    anchor: way,
    transform: path.transform,
    geometry: element('a:prstGeom', { prst: path.kind }, [element('a:avLst', {}, bend)]),
  }
}
export interface Joining {
  readonly start: Drawing
  readonly end: Drawing
  readonly fromSide: Side
  readonly toSide: Side
  readonly route: Route
  readonly look: ShapeLook | undefined
}
export function connector(
  book: WorkbookReader,
  sheet: SheetReader,
  name: string,
  { start, end, fromSide, toSide, route, look }: Joining,
) {
  const a = number(start),
    b = number(end),
    from = sitesOf(book, sheet, start).findIndex((s) => Math.round(s.angle) === facing[fromSide]),
    to = sitesOf(book, sheet, end).findIndex((s) => Math.round(s.angle) === facing[toSide])
  if (a === undefined || b === undefined || from < 0 || to < 0 || a === b) return undefined
  const line = lineBetween(book, sheet, route, { start, end, from, to })
  if (line === undefined) return undefined
  const ends = [element('a:stCxn', { id: a, idx: from }), element('a:endCxn', { id: b, idx: to })],
    drawn = element('a:ln', { w: 19050 }, [solid('#32659B'), element('a:tailEnd', { type: 'triangle' })])
  const tree = element('xdr:oneCellAnchor', {}, [
    element('xdr:cxnSp', {}, [
      element('xdr:nvCxnSpPr', {}, [nonVisual(sheet, name), element('xdr:cNvCxnSpPr', {}, ends)]),
      element('xdr:spPr', {}, [line.transform, line.geometry, drawn]),
    ]),
    element('xdr:clientData'),
  ])
  return { anchor: line.anchor, kept: asXml(looked(tree, look)) }
}
const words: ReadonlyMap<Route, string> = new Map([
  ['straight', 'straightConnector'],
  ['elbow', 'bentConnector'],
  ['curved', 'curvedConnector'],
])
export function attached(
  book: WorkbookReader,
  sheet: SheetReader,
  drawings: readonly Drawing[],
  moved: Drawing,
): readonly Drawing[] {
  const id = number(moved)
  if (id === undefined || shape(moved) === undefined) return drawings
  return drawings.map((d) => {
    const tree = anchor(d),
      link = child(tree, 'xdr:cxnSp'),
      kind = kindOf(link),
      route = routes.find((r) => kind?.startsWith(words.get(r) ?? '?') === true)
    if (tree === undefined || route === undefined) return d
    const a = item(link, 'a:stCxn'),
      b = item(link, 'a:endCxn')
    const first = attribute(a, 'id'),
      last = attribute(b, 'id')
    if (first === undefined || last === undefined || (first !== id && last !== id)) return d
    const start = drawings.find((p) => number(p) === first),
      end = drawings.find((p) => number(p) === last)
    if (start === undefined || end === undefined) return d
    const line = lineBetween(book, sheet, route, {
      start,
      end,
      from: Number(attribute(a, 'idx')),
      to: Number(attribute(b, 'idx')),
    })
    return line === undefined
      ? d
      : {
          ...d,
          anchor: line.anchor,
          kept: asXml(
            mapElements(tree, (e) =>
              e.name === 'a:xfrm'
                ? line.transform
                : e.name === 'a:prstGeom' && route !== 'straight'
                  ? line.geometry
                  : e,
            ),
          ),
        }
  })
}
export function withoutShapes(drawings: readonly Drawing[], gone: ReadonlySet<string>): readonly Drawing[] {
  const removed = new Set(drawings.flatMap((d) => (gone.has(d.id) ? (number(d) ?? []) : [])))
  return drawings
    .filter((d) => !gone.has(d.id))
    .map((d) => {
      if (removed.size === 0) return d
      const tree = anchor(d)
      if (tree === undefined || child(tree, 'xdr:cxnSp') === undefined) return d
      const drop = (c: Element | string) =>
        typeof c !== 'string' &&
        (c.name === 'a:stCxn' || c.name === 'a:endCxn') &&
        removed.has(attribute(c, 'id') ?? '')
      return {
        ...d,
        kept: asXml(
          mapElements(tree, (e) =>
            e.name === 'xdr:cNvCxnSpPr'
              ? withChildren(
                  e,
                  e.children.filter((c) => !drop(c)),
                )
              : e,
          ),
        ),
      }
    })
}
