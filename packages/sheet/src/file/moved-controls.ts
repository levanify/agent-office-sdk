import {
  attribute,
  child,
  element,
  elementsOf,
  mapElements,
  readXml,
  textOf,
  withChildren,
  writeXml,
  type Element,
} from '@office/ooxml'
import { isRefusal } from '@office/core'
import type { SheetReader } from '../model/workbook.ts'
import type { ChangedPackage } from './changed-package.ts'
import { cornersNow, type Corner, type LinkedCells } from './linked-cells.ts'
import { readShapes } from './notes.ts'
import type { Slice } from './xml-slices.ts'

const holders: ReadonlySet<string> = new Set(['controls', 'oleObjects', 'mc:AlternateContent'])
const shown = (e: Element | undefined, name: string): number => Number(textOf(child(e, name)).trim())
const yes = (text: string | undefined): boolean => text === '1' || text === 'true'
const cornerIn = (e: Element | undefined): Corner => ({ row: shown(e, 'xdr:row'), column: shown(e, 'xdr:col') })
function movedCorner(e: Element, { row, column }: Corner): Element {
  return withChildren(
    e,
    e.children.map((c) =>
      typeof c === 'string'
        ? c
        : c.name === 'xdr:row'
          ? withChildren(c, [String(row)])
          : c.name === 'xdr:col'
            ? withChildren(c, [String(column)])
            : c,
    ),
  )
}
function movedAnchor(anchor: Element, sheet: SheetReader): Element {
  const [from, to] = cornersNow(sheet, cornerIn(child(anchor, 'from')), cornerIn(child(anchor, 'to')), {
    moves: yes(attribute(anchor, 'moveWithCells')),
    sizes: yes(attribute(anchor, 'sizeWithCells')),
  })
  return withChildren(
    anchor,
    anchor.children.map((c) =>
      typeof c === 'string' ? c : c.name === 'from' ? movedCorner(c, from) : c.name === 'to' ? movedCorner(c, to) : c,
    ),
  )
}
const same = (a: Element, b: Element): boolean => writeXml(a, false) === writeXml(b, false)
export function movedObjects(slice: Slice, sheet: SheetReader, linked: LinkedCells): Slice {
  if (!holders.has(slice.name)) return slice
  const tree = readXml(slice.text),
    next = linked.links(
      mapElements(tree, (e) => (e.name === 'anchor' ? movedAnchor(e, sheet) : e)),
      sheet,
    )
  return same(tree, next) ? slice : { name: slice.name, text: writeXml(next, false) }
}
function movedShape(shape: Element, sheet: SheetReader, linked: LinkedCells): Element {
  const data = child(shape, 'x:ClientData')
  if (shape.name !== 'v:shape' || data === undefined || attribute(data, 'ObjectType') === 'Note') return shape
  const [column = 0, right = 0, row = 0, down = 0, lastColumn = 0, lastRight = 0, lastRow = 0, lastDown = 0] = textOf(
    child(data, 'x:Anchor'),
  )
    .split(',')
    .map((n) => Number(n.trim()))
  const [from, to] = cornersNow(
    sheet,
    { row, column },
    { row: lastRow, column: lastColumn },
    {
      moves: child(data, 'x:MoveWithCells') === undefined,
      sizes: child(data, 'x:SizeWithCells') === undefined,
    },
  )
  const place = [from.column, right, from.row, down, to.column, lastRight, to.row, lastDown].join(', '),
    moved = withChildren(
      data,
      data.children.map((c) => (typeof c !== 'string' && c.name === 'x:Anchor' ? element('x:Anchor', {}, [place]) : c)),
    )
  return withChildren(
    shape,
    shape.children.map((c) => (c === data ? linked.links(moved, sheet) : c)),
  )
}
export function moveControls(sheet: SheetReader, part: string, linked: LinkedCells, out: ChangedPackage): void {
  for (const { type, target, external } of out.relations(part)) {
    const text = external ? undefined : out.text(target)
    if (text === undefined) continue
    if (type.endsWith('/ctrlProp')) {
      const tree = readXml(text),
        next = linked.links(tree, sheet)
      if (!same(tree, next)) out.write(target, writeXml(next))
    }
    if (type.endsWith('/vmlDrawing') && text.includes('<x:ClientData')) {
      const tree = readShapes(text)
      if (isRefusal(tree)) continue
      const shapes = elementsOf(tree).map((s) => movedShape(s, sheet, linked)),
        next = withChildren(tree, shapes)
      if (!same({ ...tree, children: elementsOf(tree) }, next)) out.write(target, writeXml(next, false))
    }
  }
}
