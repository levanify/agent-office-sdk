import type { Box } from '../model/address.ts'
import { areaIn, boxesCrossing, boxIn, contains, crosses, meet, minus } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { mergeContent, mergeChanges, effectOf } from '../model/merge-content.ts'
import { spotsIn, type Here } from './edit-parts.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { heldOn, whyTogether } from './kept-apart.ts'
import { contentOf, type Recording } from './recording.ts'
import { loadContent } from './take-back.ts'
import { whyLinked, whyNotWrite, whyProtected, type Spot, type WhyNot, type WriteReason } from './writing.ts'
import { linksGo } from './links-go.ts'
import type { MayGo } from './links-may-go.ts'

export const mergeReasons = [
  'deleted',
  'not_allowed',
  'part_of_array',
  'part_of_sensitivity',
  'covered',
  'pivot',
  'linked',
  'unsupported',
  'unconfirmed',
  'missing_number',
  'would_lose',
  'in_the_way',
] as const
const blocks = (box: Box, how: 'merge' | 'across' | 'split'): readonly Box[] =>
  how === 'across'
    ? Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i) => ({
        ...box,
        fromRow: box.fromRow + i,
        toRow: box.fromRow + i,
      }))
    : [box]
export const mergeSpots = ({ sheet, box }: Here, how: 'merge' | 'across' | 'split'): readonly Spot[] =>
  mergeChanges(sheet, box, how)

export const emptiedBy = ({ sheet, box }: Here, how: 'merge' | 'across' | 'split'): readonly Box[] =>
  how === 'split'
    ? []
    : blocks(box, how).flatMap((b) => {
        const [first] = mergeContent(sheet, b),
          corner = { ...b, toRow: b.fromRow, toColumn: b.fromColumn }
        return first === undefined || (first.at.row === b.fromRow && first.at.column === b.fromColumn)
          ? minus(b, corner)
          : [b]
      })

export function whyNotMerge(
  book: WorkbookReader,
  here: Here,
  how: 'merge' | 'across' | 'split',
  {
    contentMayGo,
    linksMayGo,
  }: { readonly contentMayGo?: boolean | undefined; readonly linksMayGo?: MayGo | undefined },
): WhyNot<WriteReason | 'would_lose' | 'in_the_way'> | undefined {
  const { sheet, box } = here,
    locked =
      sheet.parts.protection === null
        ? undefined
        : whyProtected(
            { ...sheet, parts: { ...sheet.parts, protection: { allowed: [] } } },
            'formatCells',
            'merging cells',
          )
  if (locked !== undefined || how === 'split') return locked
  if ((how === 'across' || box.fromRow === box.toRow) && box.fromColumn === box.toColumn)
    return { reason: 'in_the_way', message: 'One cell alone cannot be merged. Name several' }
  if (box.toRow - box.fromRow > 10_000 && how === 'across')
    return { reason: 'in_the_way', message: 'Merge at most 10,000 rows across at a time' }
  const parts = blocks(box, how),
    apart = whyTogether(
      sheet,
      parts.map((b) => ({ kind: 'merge', box: b })),
      heldOn(sheet, box).filter((h) => !(h.kind === 'merge' && parts.some((b) => contains(b, h.box)))),
    )
  if (apart !== undefined) return apart
  const lost = mergeChanges(sheet, box, how)
  if (lost.length > 0 && contentMayGo !== true) {
    const preview = lost.slice(0, 10).map(effectOf).join('. ')
    const more = lost.length > 10 ? ' Showing the first 10.' : ''
    return {
      reason: 'would_lose',
      message: `${lost.length} filled ${lost.length === 1 ? 'cell would change' : 'cells would change'}.${more} ${preview}. Review the range with a person before setting "contentMayGo" to true`,
    }
  }
  return whyNotWrite(book, sheet.id, lost, { linksMayGo }) ?? whyLinked(book, sheet, emptiedBy(here, how), linksMayGo)
}
export const mergesOver = ({ sheet, box }: Here): readonly Box[] => boxesCrossing(sheet, sheet.parts.merges, box)
export function splitIn(to: Recording, id: SheetId, box: Box): void {
  const sheet = to.sheet(id)
  if (boxesCrossing(sheet, sheet.parts.merges, box).length === 0) return
  to.part(
    id,
    'merges',
    sheet.parts.merges.filter((m) => {
      const b = boxIn(sheet, m)
      return b === undefined || !crosses(b, box)
    }),
  )
}
export function mergeInto(to: Recording, { sheet, box }: Here, how: 'merge' | 'across'): void {
  const { id } = sheet
  linksGo(to, id, emptiedBy({ sheet, box }, how))
  splitIn(to, id, box)
  for (const block of blocks(box, how)) {
    const [first] = mergeContent(sheet, block),
      row = sheet.rows.keyAt(block.fromRow),
      column = sheet.columns.keyAt(block.fromColumn),
      area = areaIn(sheet, block)
    if (row === undefined || column === undefined || area === undefined) continue
    if (first !== undefined && (first.row !== row || first.column !== column)) {
      const cell = sheet.cell(first.row, first.column)
      to.content(id, row, column, loadContent(contentOf(cell)), cell?.style)
    }
    for (const spot of mergeContent(sheet, block))
      if (spot.row !== row || spot.column !== column) to.content(id, spot.row, spot.column, undefined)
    const style = sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column),
      used =
        meet(block, {
          fromRow: 1,
          fromColumn: 1,
          toRow: Math.max(sheet.used.rows, block.fromRow + 200),
          toColumn: Math.max(sheet.used.columns, block.fromColumn + 200),
        }) ?? block
    for (const spot of spotsIn(sheet, used))
      if ((sheet.cell(spot.row, spot.column)?.style ?? inheritedStyle(sheet, spot.row, spot.column)) !== style)
        to.style(id, spot.row, spot.column, style)
    to.part(id, 'merges', [...to.sheet(id).parts.merges, area])
  }
}
