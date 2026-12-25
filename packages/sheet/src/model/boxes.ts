import type { Box } from './address.ts'
import type { Area } from './cell.ts'
import { mostColumns, mostRows } from './ids.ts'
import type { SheetReader } from './workbook.ts'

export const everyCell = { fromRow: 1, toRow: mostRows, fromColumn: 1, toColumn: mostColumns } as const
export const contains = (outer: Box, inner: Box): boolean =>
  outer.fromRow <= inner.fromRow &&
  outer.toRow >= inner.toRow &&
  outer.fromColumn <= inner.fromColumn &&
  outer.toColumn >= inner.toColumn
export const meet = (a: Box, b: Box): Box | undefined => {
  const box = {
    fromRow: Math.max(a.fromRow, b.fromRow),
    fromColumn: Math.max(a.fromColumn, b.fromColumn),
    toRow: Math.min(a.toRow, b.toRow),
    toColumn: Math.min(a.toColumn, b.toColumn),
  }
  return box.fromRow > box.toRow || box.fromColumn > box.toColumn ? undefined : box
}
export const crosses = (a: Box, b: Box): boolean => meet(a, b) !== undefined
export const shifted = (box: Box, rows: number, columns: number): Box => ({
  fromRow: box.fromRow + rows,
  toRow: box.toRow + rows,
  fromColumn: box.fromColumn + columns,
  toColumn: box.toColumn + columns,
})
export const sizeOf = (box: Box): { readonly rows: number; readonly columns: number } => ({
  rows: box.toRow - box.fromRow + 1,
  columns: box.toColumn - box.fromColumn + 1,
})
export const span = (from: number, to: number): readonly number[] =>
  Array.from({ length: to - from + 1 }, (_, i) => from + i)
export const cellsIn = (box: Box): number => (box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1)
export function minus(box: Box, hole: Box): readonly Box[] {
  const cut = meet(box, hole)
  if (cut === undefined) return [box]
  const pieces: Box[] = []
  if (box.fromRow < cut.fromRow) pieces.push({ ...box, toRow: cut.fromRow - 1 })
  if (box.fromColumn < cut.fromColumn) pieces.push({ ...cut, fromColumn: box.fromColumn, toColumn: cut.fromColumn - 1 })
  if (box.toColumn > cut.toColumn) pieces.push({ ...cut, fromColumn: cut.toColumn + 1, toColumn: box.toColumn })
  if (box.toRow > cut.toRow) pieces.push({ ...box, fromRow: cut.toRow + 1 })
  return pieces
}
export function joined(boxes: readonly Box[]): readonly Box[] {
  const list = [...boxes]
  for (let i = 0; i < list.length; i++)
    for (let j = i + 1; j < list.length; j++) {
      const a = list[i],
        b = list[j]
      if (a === undefined || b === undefined) continue
      const tall =
          a.fromColumn === b.fromColumn &&
          a.toColumn === b.toColumn &&
          (a.toRow + 1 === b.fromRow || b.toRow + 1 === a.fromRow),
        wide =
          a.fromRow === b.fromRow &&
          a.toRow === b.toRow &&
          (a.toColumn + 1 === b.fromColumn || b.toColumn + 1 === a.fromColumn)
      if (!tall && !wide) continue
      list[i] = {
        fromRow: Math.min(a.fromRow, b.fromRow),
        toRow: Math.max(a.toRow, b.toRow),
        fromColumn: Math.min(a.fromColumn, b.fromColumn),
        toColumn: Math.max(a.toColumn, b.toColumn),
      }
      list.splice(j, 1)
      i = -1
      break
    }
  return list
}
export function boxIn(sheet: SheetReader, area: Area): Box | undefined {
  const fromRow = sheet.rows.positionOf(area.fromRow),
    toRow = sheet.rows.positionOf(area.toRow),
    fromColumn = sheet.columns.positionOf(area.fromColumn),
    toColumn = sheet.columns.positionOf(area.toColumn)
  return fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined
    ? undefined
    : { fromRow, fromColumn, toRow, toColumn }
}
export function boxesCrossing(sheet: SheetReader, areas: readonly Area[], near: Box): readonly Box[] {
  const { rows, columns } = sheet,
    found: Box[] = []
  for (const area of areas) {
    const fromRow = rows.positionOf(area.fromRow)
    if (fromRow === undefined || fromRow > near.toRow) continue
    const toRow = rows.positionOf(area.toRow)
    if (toRow === undefined || toRow < near.fromRow) continue
    const fromColumn = columns.positionOf(area.fromColumn),
      toColumn = columns.positionOf(area.toColumn)
    if (
      fromColumn !== undefined &&
      toColumn !== undefined &&
      fromColumn <= near.toColumn &&
      toColumn >= near.fromColumn
    )
      found.push({ fromRow, fromColumn, toRow, toColumn })
  }
  return found
}
export function areaIn(sheet: SheetReader, box: Box): Area | undefined {
  const fromRow = sheet.rows.keyAt(box.fromRow),
    toRow = sheet.rows.keyAt(box.toRow),
    fromColumn = sheet.columns.keyAt(box.fromColumn),
    toColumn = sheet.columns.keyAt(box.toColumn)
  return fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined
    ? undefined
    : { fromRow, fromColumn, toRow, toColumn }
}
const inOrder = (...differences: readonly number[]): number => differences.find((d) => d !== 0) ?? 0
const bySpan = (a: Box, b: Box): number =>
  inOrder(a.fromColumn - b.fromColumn, a.toColumn - b.toColumn, a.fromRow - b.fromRow)
const byLine = (a: Box, b: Box): number =>
  inOrder(a.fromRow - b.fromRow, a.toRow - b.toRow, a.fromColumn - b.fromColumn)
export function compact(boxes: readonly Box[], most = 2_000): readonly Box[] {
  const across: Box[] = [],
    down: Box[] = []
  for (const box of [...boxes].sort(byLine)) {
    const last = across.at(-1)
    if (
      last !== undefined &&
      last.fromRow === box.fromRow &&
      last.toRow === box.toRow &&
      box.fromColumn <= last.toColumn + 1
    )
      across[across.length - 1] = { ...last, toColumn: Math.max(last.toColumn, box.toColumn) }
    else across.push(box)
  }
  for (const box of across.sort(bySpan)) {
    const last = down.at(-1)
    if (
      last !== undefined &&
      last.fromColumn === box.fromColumn &&
      last.toColumn === box.toColumn &&
      box.fromRow <= last.toRow + 1
    )
      down[down.length - 1] = { ...last, toRow: Math.max(last.toRow, box.toRow) }
    else down.push(box)
  }
  return down.length <= most ? down : [around(down)]
}
export const around = (boxes: readonly Box[]): Box =>
  boxes.reduce((a, b) => ({
    fromRow: Math.min(a.fromRow, b.fromRow),
    fromColumn: Math.min(a.fromColumn, b.fromColumn),
    toRow: Math.max(a.toRow, b.toRow),
    toColumn: Math.max(a.toColumn, b.toColumn),
  }))
