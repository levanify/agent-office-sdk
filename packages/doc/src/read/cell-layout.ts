import { child, childrenOf } from '@office/ooxml'
import type { DocumentPages } from '../layout/document-pages.ts'
import { columnWidths, TableLook } from '../layout/table-look.ts'
import { expressionIn } from '../model/table-values.ts'
import { describeCell } from '../model/cell-span.ts'
import type { DocReader } from '../model/doc.ts'
import { rowsOf } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import { roomAt } from '../model/measures.ts'
import { allSeats, columnCount } from '../model/table-grid.ts'
import { idOf, switchOf } from '../model/tree.ts'

export type PagesForCells = (file: DocReader) => DocumentPages | undefined
function cellFragments(pages: DocumentPages | undefined, id: BlockId) {
  if (pages === undefined) return undefined
  return Array.from({ length: pages.count }, (_, i) =>
    pages
      .cellsOn(i)
      .flatMap((c) => (c.cell === id ? [{ page: i + 1, row: c.row + 1, repeated: c.repeated, ...c.frame }] : [])),
  ).flat()
}
const alignments = {
  left: 'left',
  right: 'right',
  center: 'centre',
  both: 'justified',
  distribute: 'distributed',
} as const
export function cellLayout(doc: DocReader, id: BlockId, pagesFor: PagesForCells | undefined) {
  const cell = describeCell(doc, id)
  if (cell === undefined) return undefined
  const { grid, seat, ...geometry } = cell
  const expression = expressionIn(seat.cell)
  const span: typeof geometry & { readonly expression?: string } =
    expression === undefined ? geometry : { ...geometry, expression }
  const rows = rowsOf(grid)
  const row = rows[seat.row]
  const key = row === undefined ? undefined : idOf(row)
  const count = columnCount(grid)
  const look = new TableLook(grid, { rows: rows.length, columns: count }, { doc }).cell(seat, span.rowSpan)
  const widths = columnWidths(grid, count, roomAt(doc, span.table).width, allSeats(grid)).slice(
    seat.column,
    seat.column + seat.wide,
  )
  const paragraph = childrenOf(seat.cell, 'w:p')[0]
  const alignment =
    paragraph === undefined ? 'left' : alignments[doc.formatting.paragraph(paragraph, look.inside).align]
  const vertical = look.vertical === 'center' ? 'middle' : look.vertical === 'bottom' ? 'bottom' : 'top'
  const { top, left, right, bottom } = look.lines
  const format = {
    width: widths.reduce((sum, w) => sum + w, 0),
    columnWidths: widths,
    fill: look.fill ?? null,
    vertical,
    alignment,
    borders: { top: top ?? null, bottom: bottom ?? null, left: left ?? null, right: right ?? null },
  }
  if (key === undefined) return { ...span, format }
  const first = rows.findIndex((r) => switchOf(child(r, 'w:trPr'), 'w:tblHeader') !== true)
  const properties = child(row, 'w:trPr')
  const fragments = cellFragments(pagesFor?.(doc), id)
  const flow = {
    row: key,
    headingRows: first < 0 ? rows.length : first,
    rowsMayBreak:
      switchOf(properties, 'w:cantSplit') !== true &&
      child(properties, 'w:trHeight')?.attributes['w:hRule'] !== 'exact',
    ...(fragments === undefined ? {} : { fragments }),
  }
  return { ...span, format, flow }
}
