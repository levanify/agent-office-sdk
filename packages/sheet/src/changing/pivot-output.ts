import { record, refuse } from '@office/core'
import { ChartStep } from '@office/draw'
import { Schema } from 'effect'
import { boxIn, contains, crosses } from '../model/boxes.ts'
import type { Area, Scalar } from '../model/cell.ts'
import { SheetId } from '../model/ids.ts'
import { pivotSource } from '../model/pivot-source.ts'
import { Pivot } from '../model/pivot-parts.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { putChartStep, whyNotFollowed } from './book-charts.ts'
import { lastingScalar } from './lasting.ts'
import { putWrites } from './put-writes.ts'
import type { Recording } from './recording.ts'
import { missing, saysNo } from './refusing.ts'
import { same } from './same.ts'
import { type Write, Writes } from './writes.ts'
import { whyProtected, whyNotWrite } from './writing.ts'

const matches = (area: Area, here: Area): boolean =>
  area.fromRow === here.fromRow && area.fromColumn === here.fromColumn
export const atAnchor = (sheet: SheetReader, here: Area): Pivot | undefined =>
  sheet.parts.pivots?.find(({ area }) => matches(area, here))
export function output(
  sheet: SheetReader,
  area: Area,
  cells: readonly (readonly Scalar[])[],
  keep?: Area,
): readonly Write[] {
  const box = boxIn(sheet, area),
    retained = keep === undefined ? undefined : boxIn(sheet, keep),
    writes: Write[] = []
  if (box === undefined) return writes
  for (let r = box.fromRow; r <= box.toRow; r++) {
    const row = sheet.rows.keyAt(r)
    if (row === undefined) continue
    for (let c = box.fromColumn; c <= box.toColumn; c++) {
      const column = sheet.columns.keyAt(c)
      if (
        column === undefined ||
        (retained !== undefined &&
          r >= retained.fromRow &&
          r <= retained.toRow &&
          c >= retained.fromColumn &&
          c <= retained.toColumn)
      )
        continue
      const value = cells[r - box.fromRow]?.[c - box.fromColumn] ?? null
      writes.push({ row, column, content: value === null ? {} : { typed: lastingScalar(value) } })
    }
  }
  return writes
}

export const outputFields = {
  sheet: SheetId,
  old: Schema.optional(Pivot),
  next: Schema.optional(Pivot),
  writes: Writes,
  plot: Schema.optional(ChartStep),
} as const
export const Change = record(outputFields)
export type Change = typeof Change.Type
export const linkedTo = (book: WorkbookReader, sheet: SheetId, area: Area) =>
  book.sheets.flatMap((target) =>
    (target.parts.pivots ?? [])
      .filter(
        ({ filtersFrom: link }) =>
          link?.sheet === sheet && link.row === area.fromRow && link.column === area.fromColumn,
      )
      .map((pivot) => ({ target, pivot })),
  )

export function checkOutput(book: WorkbookReader, { sheet: id, old, next, writes, plot }: Change) {
  const sheet = book.sheet(id),
    area = old?.area ?? next?.area
  if (sheet === undefined || area === undefined) return missing('The destination')
  const denied = whyProtected(sheet, 'pivotTables', 'changing pivot tables')
  if (denied !== undefined) return refuse(denied.reason, denied.message)
  if (!same(old, atAnchor(sheet, area))) return refuse('changed_since', 'Read the changed pivot before editing it')
  if (plot !== undefined) {
    const why = whyNotFollowed(book, [plot])
    if (why !== undefined) return why
  }
  const blocked = whyNotWrite(book, id, writes, { replacing: old })
  if (blocked !== undefined) return saysNo(blocked)
  const previous = old === undefined ? undefined : boxIn(sheet, old.area)
  if (next === undefined) return undefined
  const box = boxIn(sheet, next.area)
  if (box === undefined || pivotSource(book, next) === undefined) return missing('The source or destination')
  if (next.sourceArea !== undefined && next.source === id) {
    const source = boxIn(sheet, next.sourceArea)
    if (source === undefined || crosses(box, source) || (previous !== undefined && crosses(previous, source)))
      return refuse('in_the_way', 'Move the pivot outside its source range')
  }
  if (tableBoxes(sheet).some((table) => crosses(table.box, box)))
    return refuse('in_the_way', 'Move the pivot outside the data table')
  for (const { row, column } of writes) {
    const cell = sheet.cell(row, column),
      r = sheet.rows.positionOf(row),
      c = sheet.columns.positionOf(column)
    if (r === undefined || c === undefined) return missing('A pivot cell')
    if (previous !== undefined && contains(previous, { fromRow: r, toRow: r, fromColumn: c, toColumn: c })) continue
    if (cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined))
      return refuse('in_the_way', 'The pivot would cover another value. Clear the destination or choose another cell')
  }
  return undefined
}
export function applyOutput(to: Recording, { sheet, old, next, writes, plot }: Change): void {
  const pivots = (to.sheet(sheet).parts.pivots ?? []).filter((p) => old === undefined || !matches(p.area, old.area))
  if (next !== undefined) pivots.push(next)
  to.part(sheet, 'pivots', pivots.length === 0 ? undefined : pivots)
  if (plot !== undefined) putChartStep(to, plot)
  putWrites(to, sheet, writes)
}
