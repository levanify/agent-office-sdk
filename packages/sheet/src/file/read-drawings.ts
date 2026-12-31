import { Schema } from 'effect'
import { KeptXml } from '@office/core'
import { openChartOnSheet, overlayId } from '@office/draw'
import {
  attribute,
  child,
  element,
  elementsOf,
  everyElement,
  localName,
  mapElements,
  textOf,
  withChildren,
  writeXml,
  type Element,
  type Relation,
} from '@office/ooxml'
import { columnKey, mostColumns, mostRows, rowKey } from '../model/ids.ts'
import { Drawing } from '../model/sheet-parts.ts'
import { openedChart } from '../calculator/chart-cells.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { relationKind, type OpenedFile } from './opened-file.ts'
import { given } from './sheet-source.ts'
import { slicesOf, treeOf } from './xml-slices.ts'

export const anchorNames: ReadonlySet<string> = new Set([
  'xdr:twoCellAnchor',
  'xdr:oneCellAnchor',
  'xdr:absoluteAnchor',
])
export const anchorIn = (e: Element): Element | undefined => {
  for (const inside of everyElement(e)) if (anchorNames.has(inside.name)) return inside
  return undefined
}
const number = (e: Element | undefined): number => {
  const n = Number(textOf(e).trim())
  return Number.isFinite(n) ? n : 0
}
const corner = (e: Element | undefined): unknown => ({
  row: rowKey(Math.min(mostRows, number(child(e, 'xdr:row')) + 1)),
  column: columnKey(Math.min(mostColumns, number(child(e, 'xdr:col')) + 1)),
  right: number(child(e, 'xdr:colOff')),
  down: number(child(e, 'xdr:rowOff')),
})
const inFull = (value: string, relations: ReadonlyMap<string, Relation>): string => {
  const r = relations.get(value)
  return r === undefined ? value : `${relationKind(r)}${r.external ? '!' : ':'}${r.target}`
}
export function withFullLinks(e: Element, relations: ReadonlyMap<string, Relation>): Element {
  return mapElements(e, (x) =>
    Object.keys(x.attributes).some((a) => a.startsWith('r:'))
      ? {
          ...x,
          attributes: Object.fromEntries(
            Object.entries(x.attributes).map(([a, v]) => [a, a.startsWith('r:') ? inFull(v, relations) : v]),
          ),
        }
      : x,
  )
}

export type IsEditable = (part: string) => boolean
export const editableIn =
  (file: OpenedFile): IsEditable =>
  (part) => {
    const tree = file.tree(part)
    return tree !== undefined && openChartOnSheet({ xml: tree }).kind === 'editable'
  }
export function readDrawings(
  text: string,
  relations: readonly Relation[],
  number_: number,
  isEditable: IsEditable,
): readonly Drawing[] {
  const byId = new Map(relations.map((r): readonly [string, Relation] => [r.id, r]))
  return slicesOf(text)
    .children.filter((c) => c.name !== '')
    .flatMap((slice, i) => {
      const tree = treeOf(slice),
        anchor = anchorIn(tree)
      return anchor === undefined ? [] : [readOne(tree, anchor, byId, `g_${number_}a${i}`, isEditable)]
    })
}
function newerChart(
  anchor: Element,
  relations: ReadonlyMap<string, Relation>,
  isEditable: IsEditable,
): Element | undefined {
  const frame = child(child(child(anchor, 'mc:AlternateContent'), 'mc:Choice') ?? anchor, 'xdr:graphicFrame'),
    chart = child(child(child(frame, 'a:graphic'), 'a:graphicData'), 'cx:chart'),
    part = relations.get(attribute(chart, 'r:id') ?? '')
  return part !== undefined && !part.external && isEditable(part.target) ? chart : undefined
}
function readOne(
  tree: Element,
  anchor: Element,
  relations: ReadonlyMap<string, Relation>,
  id: string,
  isEditable: IsEditable,
): Drawing {
  const size = child(anchor, 'xdr:ext'),
    place = child(anchor, 'xdr:pos'),
    kind = localName(anchor.name),
    edit = attribute(anchor, 'editAs') ?? 'twoCell'
  const from =
    kind === 'absoluteAnchor'
      ? {
          row: rowKey(1),
          column: columnKey(1),
          right: Number(attribute(place, 'x') ?? 0),
          down: Number(attribute(place, 'y') ?? 0),
        }
      : corner(child(anchor, 'xdr:from'))
  const picture = child(anchor, 'xdr:pic'),
    newer = newerChart(anchor, relations, isEditable),
    instead = child(child(child(anchor, 'mc:AlternateContent'), 'mc:Fallback'), 'xdr:pic'),
    chart =
      elementsOf(anchor)
        .filter((c) => c.name === 'xdr:graphicFrame')
        .flatMap((f) => [...everyElement(f)])
        .find((e) => e.name === 'c:chart') ?? newer
  let about: Element | undefined, blip: Element | undefined
  for (const e of everyElement(anchor)) {
    if (about === undefined && e.name === 'xdr:cNvPr') about = e
    if (blip === undefined && e.name === 'a:blip') blip = e
  }
  const part = relations.get(
    (picture === undefined && (instead === undefined || chart !== undefined)
      ? attribute(chart, 'r:id')
      : attribute(blip, 'r:embed')) ?? '',
  )
  return Schema.decodeUnknownSync(Drawing)({
    id,
    anchor: {
      from,
      ...(kind === 'twoCellAnchor'
        ? { to: corner(child(anchor, 'xdr:to')) }
        : { width: Number(attribute(size, 'cx') ?? 0), height: Number(attribute(size, 'cy') ?? 0) }),
      follows:
        kind === 'absoluteAnchor' || edit === 'absolute'
          ? 'nothing'
          : kind === 'oneCellAnchor' || edit === 'oneCell'
            ? 'place'
            : 'both',
    },
    kind: picture !== undefined ? 'picture' : chart !== undefined ? 'chart' : 'kept',
    name: attribute(about, 'name') ?? '',
    ...given('about', attribute(about, 'descr')),
    ...given('part', part === undefined || part.external ? undefined : part.target),
    kept: Schema.decodeUnknownSync(KeptXml)(writeXml(withFullLinks(tree, relations), false)),
  })
}

function fullPart(file: OpenedFile, path: string): Element | undefined {
  const tree = file.tree(path)
  return tree === undefined ? undefined : withFullLinks(tree, new Map(file.parts.relations(path).map((r) => [r.id, r])))
}
export function withChart(file: OpenedFile, book: WorkbookReader, drawing: Drawing): Drawing {
  const tree = drawing.kind !== 'chart' || drawing.part === undefined ? undefined : fullPart(file, drawing.part)
  if (tree === undefined) return drawing
  const said = attribute(child(tree, 'c:userShapes'), 'r:id') ?? '',
    overlay = said.startsWith('chartUserShapes:') ? fullPart(file, said.slice(said.indexOf(':') + 1)) : undefined
  const xml =
    overlay === undefined
      ? tree
      : withChildren(
          tree,
          tree.children.map((c) =>
            typeof c !== 'string' && c.name === 'c:userShapes' ? element('c:userShapes', { 'r:id': overlayId }) : c,
          ),
        )
  return { ...drawing, ...openedChart(book, xml, overlay) }
}
