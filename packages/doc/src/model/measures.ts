import { child, childrenOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { gridOf, type Section } from './flow.ts'
import type { BlockId } from './ids.ts'
import { columnCount, seatOfCell } from './table-grid.ts'
import { isOn, lengthOf, points, switchOf, wholeOf } from './tree.ts'

export interface Column {
  readonly width: number
  readonly after: number
}
export interface PageShape {
  readonly width: number
  readonly height: number
  readonly top: number
  readonly bottom: number
  readonly left: number
  readonly right: number
  readonly header: number
  readonly footer: number
  readonly columns: readonly Column[]
  readonly line: boolean
}
export const mirroredMargins = (doc: DocReader): boolean =>
  switchOf(doc.tree(doc.related('settings') ?? ''), 'w:mirrorMargins') === true
export function bindingOf(properties: Element) {
  const margins = child(properties, 'w:pgMar')
  return {
    left: points(margins, 'w:left') ?? 72,
    right: points(margins, 'w:right') ?? 72,
    gutter: points(margins, 'w:gutter') ?? 0,
    gutterSide: switchOf(properties, 'w:rtlGutter') === true ? 'right' : 'left',
  }
}
export function pageShape(properties: Element): PageShape {
  const size = child(properties, 'w:pgSz'),
    margins = child(properties, 'w:pgMar'),
    binding = bindingOf(properties),
    width = points(size, 'w:w') ?? 612,
    height = points(size, 'w:h') ?? 792
  const left = binding.left + (binding.gutterSide === 'left' ? binding.gutter : 0),
    right = binding.right + (binding.gutterSide === 'right' ? binding.gutter : 0),
    room = Math.max(12, width - left - right)
  return {
    width,
    height,
    top: points(margins, 'w:top') ?? 72,
    bottom: points(margins, 'w:bottom') ?? 72,
    left,
    right,
    header: points(margins, 'w:header') ?? 36,
    footer: points(margins, 'w:footer') ?? 36,
    ...columnsIn(child(properties, 'w:cols'), room),
  }
}
export const hasOwnWidths = (cols: Element | undefined): boolean =>
  child(cols, 'w:col') !== undefined && !isOn(cols?.attributes['w:equalWidth'] ?? '1')
function columnsIn(cols: Element | undefined, room: number): Pick<PageShape, 'columns' | 'line'> {
  const count = Math.max(1, Math.min(45, wholeOf(cols?.attributes['w:num']) ?? 1)),
    space = points(cols, 'w:space') ?? 36,
    own = childrenOf(cols, 'w:col'),
    line = isOn(cols?.attributes['w:sep'] ?? '0')
  if (hasOwnWidths(cols))
    return {
      columns: own.map((c) => ({
        width: lengthOf(c.attributes['w:w']) ?? room / own.length,
        after: lengthOf(c.attributes['w:space']) ?? 0,
      })),
      line,
    }
  const width = Math.max(12, (room - space * (count - 1)) / count)
  return { columns: Array.from({ length: count }, (_, i) => ({ width, after: i === count - 1 ? 0 : space })), line }
}
export function sectionOf(doc: DocReader, id: BlockId | null): Section | undefined {
  const at = id === null ? 0 : (doc.blockAt(id) ?? 0)
  return doc.sections.find((s) => at >= s.from && at < s.to) ?? doc.sections.at(-1)
}
export interface Room {
  readonly width: number
  readonly height: number
}
export function roomAt(doc: DocReader, id: BlockId | null): Room {
  const path = id === null ? [] : (doc.storyOf(id)?.pathTo(id) ?? []),
    cell = path.findLast((e) => e.name === 'w:tc'),
    table = path.findLast((e) => e.name === 'w:tbl')
  const top = path.find((e) => e.name === 'w:tbl' || e.name === 'w:p'),
    topId = top?.attributes['k'],
    section =
      doc.sections.find((s) => s.id === topId) ?? sectionOf(doc, doc.blocks.find((b) => b.id === topId)?.id ?? id),
    shape = pageShape(section?.properties ?? { name: 'w:sectPr', attributes: {}, children: [] })
  const page = { width: shape.columns[0]?.width ?? 451, height: shape.height - shape.top - shape.bottom }
  if (cell === undefined || table === undefined) return page
  const seat = seatOfCell(table, cell),
    grid = gridOf(table).map((g) => points(g, 'w:w') ?? 0)
  if (seat === undefined) return page
  const width = grid.slice(seat.column, seat.column + seat.wide).reduce((sum, w) => sum + w, 0)
  return {
    width: Math.max(20, (width > 0 ? width : page.width / Math.max(1, columnCount(table))) - 10.8),
    height: page.height,
  }
}
