import type { Box } from '../model/address.ts'
import { areaIn, boxIn, contains, crosses, meet } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { filledIn, spotsIn, type Here } from './edit-parts.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { contentOf, type Recording } from './recording.ts'
import { blocksOf } from './splitting.ts'
import { loadContent } from './take-back.ts'
import { whyNotWrite, whyProtected, type Spot, type WhyNot, type WriteReason } from './writing.ts'
import { linksGo } from './links-go.ts'

export const mergeReasons = ['deleted', 'not_allowed', 'part_of_array', 'part_of_sensitivity', 'covered', 'pivot', 'linked', 'unsupported', 'unconfirmed', 'missing_number', 'loses_content', 'in_the_way'] as const
const blocks = (box: Box, how: 'merge' | 'across' | 'split'): readonly Box[] => (how === 'across' ? Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i) => ({ ...box, fromRow: box.fromRow + i, toRow: box.fromRow + i })) : [box])
const full = (sheet: SheetReader, box: Box): readonly (Spot & { readonly at: { readonly row: number; readonly column: number } })[] => [...filledIn(sheet, box)].filter(({ row, column }) => { const cell = sheet.cell(row, column); return cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined) }).sort((a, b) => (a.at.row === b.at.row ? a.at.column - b.at.column : a.at.row - b.at.row))
export const mergeSpots = ({ sheet, box }: Here, how: 'merge' | 'across' | 'split'): readonly Spot[] => blocks(box, how).flatMap((b) => { const list = full(sheet, b), [first] = list; return first === undefined ? [] : first.at.row === b.fromRow && first.at.column === b.fromColumn ? list.slice(1) : list })

export function whyNotMerge(book: WorkbookReader, here: Here, how: 'merge' | 'across' | 'split', { contentMayGo, linksMayGo }: { readonly contentMayGo?: boolean | undefined; readonly linksMayGo?: boolean | undefined }): WhyNot<WriteReason | 'loses_content' | 'in_the_way'> | undefined {
  const { sheet, box } = here, locked = sheet.parts.protection === null ? undefined : whyProtected({ ...sheet, parts: { ...sheet.parts, protection: { allowed: [] } } }, 'formatCells', 'merging cells')
  if (locked !== undefined || how === 'split') return locked
  const wrong = (what: string): WhyNot<'in_the_way'> => ({ reason: 'in_the_way', message: `${what} is in the way. Merged cells cannot overlap it` })
  if (box.fromRow === box.toRow && box.fromColumn === box.toColumn) return { reason: 'in_the_way', message: 'One cell alone cannot be merged. Name several' }
  if (box.toRow - box.fromRow > 10_000 && how === 'across') return { reason: 'in_the_way', message: 'Merge at most 10,000 rows across at a time' }
  const table = tableBoxes(sheet).find((t) => crosses(t.box, box)), block = blocksOf(sheet).find((b) => crosses(b.box, box)), cut = sheet.parts.merges.flatMap((m) => boxIn(sheet, m) ?? []).find((m) => crosses(m, box) && !blocks(box, how).some((b) => contains(b, m)))
  const list = full(sheet, box), spill = list.some(({ row, column }) => { const cell = sheet.cell(row, column); return cell?.spilledFrom !== undefined || cell?.formula?.kind === 'dynamic' })
  if (table !== undefined) return wrong(`The table ${table.table.name}`)
  if (block !== undefined) return wrong(block.kind === 'array' ? 'An array formula' : 'A sensitivity table')
  if (spill) return wrong('A formula that fills several cells')
  if (cut !== undefined) return wrong('Another merged cell')
  const lost = mergeSpots(here, how)
  if (lost.length > 0 && contentMayGo !== true) return { reason: 'loses_content', message: `${lost.length} filled cells would lose their content, or move to the first cell. Ask a person, and then add "contentMayGo": true` }
  const pivot = whyNotWrite(book, sheet.id, lost, { linksMayGo })
  return pivot
}
export function splitIn(to: Recording, id: SheetId, box: Box): void {
  const sheet = to.sheet(id)
  to.part(id, 'merges', sheet.parts.merges.filter((m) => { const b = boxIn(sheet, m); return b === undefined || !crosses(b, box) }))
}
export function mergeInto(to: Recording, { sheet, box }: Here, how: 'merge' | 'across'): void {
  const { id } = sheet
  splitIn(to, id, box)
  for (const block of blocks(box, how)) {
    const [first] = full(sheet, block), row = sheet.rows.keyAt(block.fromRow), column = sheet.columns.keyAt(block.fromColumn), area = areaIn(sheet, block)
    if (row === undefined || column === undefined || area === undefined) continue
    if (first !== undefined && (first.row !== row || first.column !== column)) { const cell = sheet.cell(first.row, first.column); linksGo(to, id, [block]); to.content(id, row, column, loadContent(contentOf(cell)), cell?.style) }
    for (const spot of full(sheet, block)) if (spot.row !== row || spot.column !== column) to.content(id, spot.row, spot.column, undefined)
    const style = sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column), used = meet(block, { fromRow: 1, fromColumn: 1, toRow: Math.max(sheet.used.rows, block.fromRow + 200), toColumn: Math.max(sheet.used.columns, block.fromColumn + 200) }) ?? block
    for (const spot of spotsIn(sheet, used)) if ((sheet.cell(spot.row, spot.column)?.style ?? inheritedStyle(sheet, spot.row, spot.column)) !== style) to.style(id, spot.row, spot.column, style)
    to.part(id, 'merges', [...to.sheet(id).parts.merges, area])
  }
}
