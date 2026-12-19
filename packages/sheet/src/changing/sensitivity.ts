import { isRefusal, refuse, type Refusal } from '@office/core'
import { readFormula } from '../calculator/formula-text.ts'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import { areaIn, boxIn, contains, crosses, sizeOf } from '../model/boxes.ts'
import type { Area, Formula, Reference } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { clearing } from './clearing.ts'
import type { Here } from './edit-parts.ts'
import { heldOn, whyTogether } from './kept-apart.ts'
import { whyNotFrozen } from './became-values.ts'
import { putWrites } from './put-writes.ts'
import type { Recording } from './recording.ts'
import type { Located } from './where.ts'
import { locateCell } from './where.ts'
import { blockOf, nameOf, whyGuarded, whyNotWrite, type Spot, type WhyNot, type WriteReason } from './writing.ts'
import { spotsIn } from './edit-parts.ts'

export const tableReasons = ['deleted', 'not_allowed', 'in_the_way', 'other_sheet', 'would_cover', 'missing_number', 'unconfirmed', 'part_of_array', 'part_of_sensitivity', 'covered', 'pivot', 'linked'] as const
export interface Inputs { readonly row: Reference | undefined; readonly column: Reference | undefined }
export interface Existing { readonly box: Box; readonly area: Area; readonly inputs: Inputs }
const mostResults = 10_000

export function existingTable(sheet: SheetReader, spot: Spot): Existing | undefined {
  const block = blockOf(sheet, spot), formula = block?.kind === 'data_table' ? sheet.cell(block.area.fromRow, block.area.fromColumn)?.formula : undefined
  if (block === undefined || formula === undefined) return undefined
  const comma = formula.parts.findIndex((p) => typeof p === 'string' && p.includes(',')), input = (from: number, to: number): Reference | undefined => formula.parts.slice(from, to).find((p) => typeof p !== 'string')
  return { box: block.box, area: block.area, inputs: { row: input(0, comma), column: input(comma, formula.parts.length) } }
}
const withEdges = (results: Box): Box => ({ ...results, fromRow: results.fromRow - 1, fromColumn: results.fromColumn - 1 })
export function tableWith(sheet: SheetReader, spot: Spot): Existing | Refusal<'invalid'> | undefined {
  const own = existingTable(sheet, spot), at = boxIn(sheet, { fromRow: spot.row, toRow: spot.row, fromColumn: spot.column, toColumn: spot.column })
  if (own !== undefined || at === undefined) return own
  const [one, other] = heldOn(sheet).filter((h) => h.kind === 'data_table' && contains(withEdges(h.box), at)), first = one === undefined ? undefined : areaIn(sheet, one.box)
  if (one !== undefined && other !== undefined) return refuse('invalid', `${nameOf(sheet, at)} is on the edge of two sensitivity tables. Name a result instead: one has ${nameOf(sheet, one.box)}, the other ${nameOf(sheet, other.box)}`)
  return first === undefined ? undefined : existingTable(sheet, { row: first.fromRow, column: first.fromColumn })
}
export function tableFormula(book: WorkbookReader, sheet: SheetReader, inputs: Inputs): Formula | Refusal<'invalid'> {
  const said = (r: Reference | undefined): string => { const box = r === undefined ? undefined : boxIn(sheet, r.area); return box === undefined ? '' : writeBox(box) }
  const read = readFormula(`=TABLE(${said(inputs.row)},${said(inputs.column)})`, { book, sheet })
  return isRefusal(read) ? read : { ...read, kind: 'data_table' }
}
export function inputCell(book: WorkbookReader, home: SheetReader, address: string): Reference | Refusal<'invalid' | 'deleted' | 'not_allowed' | 'other_sheet'> {
  const found = locateCell(book, address.includes('!') || book.sheets.length === 1 ? address : `${quotedSheet(home.name)}!${address}`)
  if (isRefusal(found)) return found
  if (found.sheet.id !== home.id) return refuse('other_sheet', `Excel needs the input on the same sheet as the table. Put a cell on ${home.name} that the model uses, and name that one`)
  return { sheet: undefined, lastSheet: undefined, shape: 'cell', area: found.area, fixed: { fromRow: false, fromColumn: false, toRow: false, toColumn: false } }
}
export const insideTable = (sheet: SheetReader, results: Box, input: Reference | undefined): boolean => { const at = input === undefined ? undefined : boxIn(sheet, input.area); return at !== undefined && contains(withEdges(results), at) }
export function resultsIn({ sheet, box, whole }: Located): Area | Refusal<'invalid'> {
  const { rows, columns } = sizeOf(box), inside = { ...box, fromRow: box.fromRow + 1, fromColumn: box.fromColumn + 1 }, area = rows < 2 || columns < 2 ? undefined : areaIn(sheet, inside)
  if (whole !== 'cells' || area === undefined) return refuse('invalid', 'The range holds the inputs along the top and down the left, the formula, and the results. So it needs at least two rows and two columns, such as Revenue!B20:F26')
  return (rows - 1) * (columns - 1) > mostResults ? refuse('invalid', `A sensitivity table may have ${mostResults} results, and this one has ${(rows - 1) * (columns - 1)}`) : area
}
export interface TableChange { readonly old: Area | undefined; readonly next: Area | undefined; readonly kept: readonly Spot[]; readonly mayCover: boolean; readonly oldIsFine: boolean }
export function whyNotTable(book: WorkbookReader, sheet: SheetReader, { old, next, kept, mayCover, oldIsFine }: TableChange): WhyNot<WriteReason | 'in_the_way' | 'would_cover' | 'missing_number' | 'unconfirmed'> | undefined {
  const was = old === undefined ? undefined : boxIn(sheet, old), box = next === undefined ? undefined : boxIn(sheet, next), guarded = whyGuarded(sheet, 'changing sensitivity tables')
  if (old !== undefined && was === undefined || next !== undefined && box === undefined) return { reason: 'deleted', message: 'A part of that table is not there any more. Read the sheet again' }
  if (guarded !== undefined) return guarded
  const frozen = whyNotFrozen(sheet, kept, oldIsFine)
  if (frozen !== undefined || box === undefined) return frozen
  const fresh = spotsIn(sheet, box).filter((s) => { const block = blockOf(sheet, s); return was === undefined || block === undefined || block.kind !== 'data_table' || !crosses(block.box, was) })
  const merge = sheet.parts.merges.flatMap((m) => boxIn(sheet, m) ?? []).find((m) => crosses(m, box)), open = new Set(fresh.map((s) => `${s.row}/${s.column}`)), filled = mayCover ? undefined : clearing({ sheet, box }).find((s) => open.has(`${s.row}/${s.column}`))
  if (merge !== undefined) return { reason: 'covered', message: `${nameOf(sheet, merge)} is a merged cell. Split it first with mergeCells` }
  const apart = whyTogether(sheet, [{ kind: 'data_table', box }], heldOn(sheet).filter((h) => !(h.kind === 'data_table' && was !== undefined && crosses(h.box, was))))
  if (apart !== undefined) return apart
  const filledBox = filled === undefined ? undefined : boxIn(sheet, { fromRow: filled.row, toRow: filled.row, fromColumn: filled.column, toColumn: filled.column })
  return filledBox !== undefined ? { reason: 'would_cover', message: `The results would cover ${nameOf(sheet, filledBox)}, which is filled. Choose another place, or add "mayCover": true if that may go` } : whyNotWrite(book, sheet.id, fresh)
}
export function putTable(to: Recording, id: SheetId, { old, next, formula, kept }: { readonly old: Here | undefined; readonly next: Here | undefined; readonly formula: Formula | undefined; readonly kept: Parameters<typeof putWrites>[2] }): void {
  if (old !== undefined) putWrites(to, id, spotsIn(old.sheet, old.box).map((s) => ({ ...s, content: {} })))
  putWrites(to, id, kept)
  const first = next === undefined ? undefined : areaIn(next.sheet, next.box)
  if (next === undefined || formula === undefined || first === undefined) return
  const spots = spotsIn(next.sheet, next.box), from: { readonly row: RowKey; readonly column: ColumnKey } = { row: first.fromRow, column: first.fromColumn }
  putWrites(to, id, spots.map((s) => ({ ...s, content: {} })))
  for (const { row, column } of spots) to.content(id, row, column, row === from.row && column === from.column ? { typed: null, formula: { ...formula, area: first }, result: { state: 'missing' } } : { typed: null, result: { state: 'missing' }, spilledFrom: from })
}
