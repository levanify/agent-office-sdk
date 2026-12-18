import { boxIn, contains, crosses } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { whyNotShift } from './holds-positions.ts'
import { pivotBoxes } from './pivots.ts'
import type { Write } from './writes.ts'
import { nameOf, whyProtected, type WhyNot } from './writing.ts'

export type ShiftReason = 'deleted' | 'not_allowed' | 'unsupported' | 'falls_off' | 'would_split' | 'heading' | 'pivot' | 'everything'
export const openReasons = ['deleted', 'not_allowed', 'unsupported', 'falls_off', 'would_split', 'heading', 'pivot', 'everything', 'covered'] as const
export const shiftReasons = ['deleted', 'not_allowed', 'unsupported', 'falls_off', 'would_split', 'heading', 'pivot', 'everything'] as const
const kinds: Readonly<Record<'array' | 'data_table', string>> = { array: 'the array formula', data_table: 'the sensitivity table' }

export function blocksOf(sheet: SheetReader): readonly { readonly kind: 'array' | 'data_table'; readonly box: Box }[] {
  const found: { readonly kind: 'array' | 'data_table'; readonly box: Box }[] = []
  for (const line of sheet.filledRows.values()) for (const { formula } of line.values()) {
    if (formula?.area === undefined || formula.kind !== 'array' && formula.kind !== 'data_table') continue
    const box = boxIn(sheet, formula.area)
    if (box !== undefined) found.push({ kind: formula.kind, box })
  }
  return found
}
const split = (sheet: SheetReader, kind: 'array' | 'data_table', box: Box): WhyNot<'would_split'> => ({ reason: 'would_split', message: `This would split ${kinds[kind]} in ${nameOf(sheet, box)}. Include all of it, or remove it first` })

export function whyNotOpen(book: WorkbookReader, sheet: SheetReader, way: 'rows' | 'columns', position: number, count: number): WhyNot<ShiftReason> | undefined {
  const rows = way === 'rows', stopped = whyNotShift(book) ?? whyProtected(sheet, rows ? 'insertRows' : 'insertColumns', `inserting ${way}`)
  if (stopped !== undefined) return stopped
  const inside = (box: Box): boolean => (rows ? box.fromRow < position && box.toRow >= position : box.fromColumn < position && box.toColumn >= position)
  const block = blocksOf(sheet).find(({ box }) => inside(box)), pivot = pivotBoxes(book, sheet).find(inside), { used } = sheet
  if (block !== undefined) return split(sheet, block.kind, block.box)
  if (pivot !== undefined) return { reason: 'pivot', message: `${nameOf(sheet, pivot)} is a pivot table, which only Excel can change` }
  if ((rows ? used.rows + count > mostRows && used.rows >= position : used.columns + count > mostColumns && used.columns >= position) || count >= (rows ? mostRows : mostColumns) - position + 1) return { reason: 'falls_off', message: `Content would fall off the end of the sheet. A sheet has ${mostRows} rows and ${mostColumns} columns` }
  return undefined
}
export function whyCovered(sheet: SheetReader, way: 'rows' | 'columns', position: number, writes: readonly Pick<Write, 'row' | 'column' | 'content'>[]): WhyNot<'covered'> | undefined {
  const rows = way === 'rows', filled = new Set(writes.filter(({ content }) => content.typed !== undefined || content.formula !== undefined).map((w) => (rows ? sheet.columns.positionOf(w.column) : sheet.rows.positionOf(w.row))))
  const merge = sheet.parts.merges.flatMap((m) => boxIn(sheet, m) ?? []).find((m) => (rows ? m.fromRow : m.fromColumn) < position && (rows ? m.toRow : m.toColumn) >= position && [...filled].some((at) => at !== undefined && at >= (rows ? m.fromColumn : m.fromRow) && at <= (rows ? m.toColumn : m.toRow)))
  return merge === undefined ? undefined : { reason: 'covered', message: `The merged cell ${nameOf(sheet, merge)} would cover what you write in the new ${way}. Leave those values out, or split the cell first with mergeCells` }
}
export function whyNotRemove(book: WorkbookReader, sheet: SheetReader, way: 'rows' | 'columns', boxes: readonly Box[]): WhyNot<ShiftReason> | undefined {
  const rows = way === 'rows', stopped = whyNotShift(book) ?? whyProtected(sheet, rows ? 'deleteRows' : 'deleteColumns', `deleting ${way}`)
  if (stopped !== undefined) return stopped
  const whole = (box: Box): boolean => boxes.some((b) => contains(b, box)), partly = (box: Box): boolean => !wholly(box) && boxes.some((b) => crosses(b, box)), wholly = (box: Box): boolean => whole(box) || lines(box, rows).every((at) => boxes.some((b) => (rows ? b.fromRow <= at && b.toRow >= at : b.fromColumn <= at && b.toColumn >= at)))
  const block = blocksOf(sheet).find(({ box }) => partly(box)), pivot = pivotBoxes(book, sheet).find((box) => boxes.some((b) => crosses(b, box)))
  if (block !== undefined) return split(sheet, block.kind, block.box)
  if (pivot !== undefined) return { reason: 'pivot', message: `${nameOf(sheet, pivot)} is a pivot table, which only Excel can change` }
  for (const { table, box, firstData, lastData } of tableBoxes(sheet)) {
    if (!partly(box) || !rows) continue
    if (table.headings && boxes.some((b) => crosses(b, { ...box, toRow: box.fromRow }))) return { reason: 'heading', message: `Row ${box.fromRow} holds the headings of the table ${table.name}. Delete the whole table, or make it ordinary cells with removeTable first` }
    if (wholly({ ...box, fromRow: firstData, toRow: lastData })) return { reason: 'heading', message: `This would leave the table ${table.name} without rows. Leave one, delete the whole table, or use removeTable first` }
  }
  const all = boxes.reduce((n, b) => n + (rows ? b.toRow - b.fromRow : b.toColumn - b.fromColumn) + 1, 0), last = rows ? mostRows : mostColumns
  if (all >= last - 1 || boxes.some((b) => (rows ? b.toRow : b.toColumn) === last)) return { reason: 'everything', message: `A sheet keeps at least its last ${rows ? 'row' : 'column'}. To empty a sheet, use clearCells` }
  return undefined
}
const lines = (box: Box, rows: boolean): readonly number[] => { const from = rows ? box.fromRow : box.fromColumn, to = rows ? box.toRow : box.toColumn; return Array.from({ length: to - from + 1 }, (_, i) => from + i) }
