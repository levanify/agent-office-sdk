import type { Box } from '../model/address.ts'
import { areaIn, boxIn, contains, crosses, minus } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import { filledIn, type Here } from './edit-parts.ts'
import { each } from './follow-parts.ts'
import { clearParts } from './parts-arrive.ts'
import { putWrites } from './put-writes.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Recording } from './recording.ts'
import type { Spot } from './writing.ts'

export const clearing = ({ sheet, box }: Here): readonly Spot[] => [...filledIn(sheet, box)].filter(({ row, column }) => { const cell = sheet.cell(row, column); return cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined) })
export function clearCellsIn(to: Recording, id: SheetId, box: Box, what: 'content' | 'formats' | 'notes' | 'hyperlinks' | 'everything'): void {
  const sheet = to.sheet(id), all = what === 'everything', inside = (b: Box | undefined): boolean => b !== undefined && contains(box, b)
  if (what === 'content' || all) putWrites(to, id, clearing({ sheet, box }).map(({ row, column }) => ({ row, column, content: {} })))
  if (what === 'formats' || all) {
    for (const { row, column } of Array.from(filledIn(sheet, box))) to.style(id, row, column, 0)
    plainLines(to, id, box)
    clearParts(to, id, box, { rules: true, notes: false })
  }
  if (what === 'notes' || all) to.part(id, 'notes', each(sheet.parts.notes, (n) => (inside(boxIn(sheet, { fromRow: n.row, toRow: n.row, fromColumn: n.column, toColumn: n.column })) ? undefined : n)))
  if (what === 'hyperlinks' || all) to.part(id, 'links', sheet.parts.links.flatMap((link) => { const at = boxIn(sheet, link.area); return at === undefined || !crosses(at, box) ? [link] : minus(at, box).flatMap((b) => { const area = areaIn(sheet, b); return area === undefined ? [] : [{ ...link, area }] }) }))
}
export const isWholeRows = (to: Pick<Here, 'sheet'>, box: Box): boolean => box.fromColumn === 1 && box.toColumn === to.sheet.columns.length
export const isWholeColumns = (to: Pick<Here, 'sheet'>, box: Box): boolean => box.fromRow === 1 && box.toRow === to.sheet.rows.length
function plainLines(to: Recording, id: SheetId, box: Box): void {
  const sheet = to.sheet(id), rows = isWholeRows({ sheet }, box), columns = isWholeColumns({ sheet }, box)
  if (rows) to.rowSizes(id, new Map([...sheet.rowSizes].flatMap(([key, { style, ...size }]) => { const at = sheet.rows.positionOf(key); return style === undefined || at === undefined || at < box.fromRow || at > box.toRow ? [] : [[key, size] as const] })))
  if (columns) to.columnSizes(id, new Map([...sheet.columnSizes].flatMap(([key, { style, ...size }]) => { const at = sheet.columns.positionOf(key); return style === undefined || at === undefined || at < box.fromColumn || at > box.toColumn ? [] : [[key, size] as const] })))
  const { used } = sheet
  if (!rows && !columns && (sheet.rowSizes.size > 0 || sheet.columnSizes.size > 0)) for (let r = box.fromRow; r <= Math.min(box.toRow, used.rows); r++) for (let c = box.fromColumn; c <= Math.min(box.toColumn, used.columns); c++) {
    const row = sheet.rows.keyAt(r), column = sheet.columns.keyAt(c)
    if (row !== undefined && column !== undefined && sheet.cell(row, column) === undefined && inheritedStyle(sheet, row, column) !== 0) to.style(id, row, column, 0)
  }
}
