import { boxOfReference } from '../calculator/formula-reference.ts'
import { readSpot, writeBox, type Box } from '../model/address.ts'
import type { Area } from '../model/cell.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export interface View { readonly book: WorkbookReader; readonly sheet: SheetReader }

export const areaOf = (box: Box): Area => ({ fromRow: rowKey(box.fromRow), fromColumn: columnKey(box.fromColumn), toRow: rowKey(box.toRow), toColumn: columnKey(box.toColumn) })
export function areaIn(text: string | undefined): Area | undefined {
  const box = text === undefined ? undefined : readSpot(text)?.box
  return box === undefined ? undefined : areaOf(box)
}
export const areasIn = (text: string | undefined): readonly Area[] => (text ?? '').split(/\s+/).flatMap((ref) => { const area = ref === '' ? undefined : areaIn(ref); return area === undefined ? [] : [area] })

export const boxIn = (sheet: SheetReader, area: Area): Box | undefined => boxOfReference(sheet, { shape: 'range', area })
export function refOf(sheet: SheetReader, area: Area): string | undefined {
  const box = boxIn(sheet, area)
  return box === undefined ? undefined : writeBox(box)
}
export const refsOf = (sheet: SheetReader, areas: readonly Area[]): string | undefined => {
  const refs = areas.flatMap((a) => refOf(sheet, a) ?? [])
  return refs.length === 0 ? undefined : refs.join(' ')
}
export const overlap = (a: Box, b: Box): boolean => a.fromRow <= b.toRow && b.fromRow <= a.toRow && a.fromColumn <= b.toColumn && b.fromColumn <= a.toColumn
export const inBox = (box: Box, row: number, column: number): boolean => row >= box.fromRow && row <= box.toRow && column >= box.fromColumn && column <= box.toColumn
export const sizeOf = (box: Box): number => (box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1)
