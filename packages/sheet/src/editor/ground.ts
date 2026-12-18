import type { Box } from '../model/address.ts'
import type { Cell } from '../model/cell.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import type { SheetReader } from '../model/workbook.ts'
import { isInside, type Spot } from './states/choosing.ts'

export interface Ground {
  readonly sheet: SheetReader
  readonly rows: number
  readonly columns: number
  readonly used: { readonly rows: number; readonly columns: number }
  readonly merges: readonly Box[]
  readonly levels: { readonly rows: number; readonly columns: number }
  readonly cellAt: (row: number, column: number) => Cell | undefined
  readonly filled: (row: number, column: number) => boolean
  readonly shownRow: (row: number) => boolean
  readonly shownColumn: (column: number) => boolean
  readonly mergeAt: (spot: Spot) => Box | undefined
}
export function groundOf(sheet: SheetReader): Ground {
  const { used } = sheet, merges = sheet.parts.merges.flatMap((area) => boxOfReference(sheet, { shape: 'range', area }) ?? []), byRow = new Map<number, Box[]>()
  for (const box of merges) if (box.toRow - box.fromRow < 10_000) for (let row = box.fromRow; row <= box.toRow; row++) byRow.set(row, [...byRow.get(row) ?? [], box])
  const tall = merges.filter((box) => box.toRow - box.fromRow >= 10_000)
  const cellAt = (row: number, column: number): Cell | undefined => {
    const r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column)
    return r === undefined || c === undefined ? undefined : sheet.cell(r, c)
  }
  return {
    sheet, used, merges, levels: { rows: deepest(sheet.rowSizes), columns: deepest(sheet.columnSizes) }, cellAt, rows: sheet.rows.length, columns: sheet.columns.length,
    filled: (row, column) => { const cell = cellAt(row, column); return cell !== undefined && (cell.formula !== undefined || cell.typed !== null || cell.spilledFrom !== undefined) },
    shownRow: (row) => { const key = sheet.rows.keyAt(row); return key !== undefined && sheet.rowSizes.get(key)?.hidden !== true },
    shownColumn: (column) => { const key = sheet.columns.keyAt(column); return key !== undefined && sheet.columnSizes.get(key)?.hidden !== true },
    mergeAt: (spot) => byRow.get(spot.row)?.find((box) => isInside(box, spot)) ?? tall.find((box) => isInside(box, spot)),
  }
}
function deepest(sizes: ReadonlyMap<unknown, { readonly level: number }>): number { let most = 0; for (const { level } of sizes.values()) if (level > most) most = level; return most }
export const boxAt = (ground: Ground, spot: Spot): Box => ground.mergeAt(spot) ?? { fromRow: spot.row, toRow: spot.row, fromColumn: spot.column, toColumn: spot.column }
export const overlapping = (a: Box, b: Box): boolean => a.fromRow <= b.toRow && b.fromRow <= a.toRow && a.fromColumn <= b.toColumn && b.fromColumn <= a.toColumn
export const around = (a: Box, b: Box): Box => ({ fromRow: Math.min(a.fromRow, b.fromRow), toRow: Math.max(a.toRow, b.toRow), fromColumn: Math.min(a.fromColumn, b.fromColumn), toColumn: Math.max(a.toColumn, b.toColumn) })
export function wholeMerges(ground: Ground, box: Box): Box {
  if (box.toRow - box.fromRow >= ground.rows - 1 || box.toColumn - box.fromColumn >= ground.columns - 1) return box
  let now = box
  for (let grown = true; grown;) {
    grown = false
    for (const merge of ground.merges) if (overlapping(now, merge)) { const next = around(now, merge); if (next.fromRow !== now.fromRow || next.toRow !== now.toRow || next.fromColumn !== now.fromColumn || next.toColumn !== now.toColumn) { now = next; grown = true } }
  }
  return now
}
export const withinUsed = (ground: Ground, box: Box): Box => ({ ...box, toRow: Math.max(box.fromRow, Math.min(box.toRow, ground.used.rows)), toColumn: Math.max(box.fromColumn, Math.min(box.toColumn, ground.used.columns)) })
