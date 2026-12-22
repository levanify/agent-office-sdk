import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { cellsIn, LinkedNumber } from '@office/draw'
import { columnLetters } from '../../model/address.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { isCovered, mapCells, rangeNamed, type CellRange } from '../../model/table-cells.ts'
import { withBorders } from '../../model/table-borders.ts'
import { CellStyleInput, tableAt, tableChanges, Texts, withCellStyle, writtenCells } from '../../model/table-edit.ts'
import { At, changes, keepsLinks } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const Source = z
  .strictObject({
    artifact: LinkedNumber.shape.artifact,
    range: z
      .string()
      .min(1)
      .max(2000)
      .describe('Sheet-qualified rectangle with one source cell per table cell, such as Sales!B3:C8'),
    sourceRevision: z.int().nonnegative().optional().describe('Require the model revision seen in preview'),
  })
  .describe('Keep these cells linked to the spreadsheet. Use instead of content. Up to 500 cells.')
function linkedCells({ artifact, range }: z.infer<typeof Source>, target: CellRange) {
  const box = cellsIn(range)
  if (box === undefined || box.row < 1 || box.lastColumn > 16384 || box.lastRow > 1048576)
    return refuse('invalid', 'Name a spreadsheet range such as Sales!B3:C8')
  const rows = target.bottom - target.top + 1,
    columns = target.right - target.left + 1
  if (box.lastRow - box.row + 1 !== rows || box.lastColumn - box.column + 1 !== columns)
    return refuse('invalid', `Choose a range with ${rows} rows and ${columns} columns to match the table cells`)
  if (rows * columns > 500) return refuse('invalid', 'Link up to 500 table cells at a time')
  const sheet = range.slice(0, range.lastIndexOf('!') + 1).trim()
  return Array.from({ length: rows }, (_, y) =>
    Array.from({ length: columns }, (_, x) => ({
      linked: { artifact, address: sheet + columnLetters(box.column + x) + (box.row + y) },
    })),
  )
}
export const setTableCells = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setTableCells',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Write table cells, link them to a spreadsheet range or change their appearance',
  input: z.strictObject({
    table: At,
    cells: z.string().min(1).max(50).describe('B2, A1:C3 or all'),
    content: Texts.optional(),
    source: Source.optional(),
    style: CellStyleInput.optional(),
    linksMayGo: z.boolean().optional(),
  }),
  resolve: (deck, input, context) => {
    const place = tableAt(deck, input.table),
      { style } = input
    if (isRefusal(place)) return place
    const range = rangeNamed(place.table, input.cells)
    if (isRefusal(range)) return range
    if (input.source !== undefined && input.content !== undefined)
      return refuse('invalid', 'Choose either linked spreadsheet cells or content')
    const content = input.source === undefined ? input.content : linkedCells(input.source, range)
    if (content !== undefined && isRefusal(content)) return content
    if (content === undefined && style === undefined) return refuse('invalid', 'Give content, source or style')
    const written =
      content === undefined
        ? { table: place.table, lost: [], linked: [] }
        : writtenCells(deck, place, range, content, context)
    if (isRefusal(written)) return written
    if (input.source !== undefined) {
      let revision = input.source.sourceRevision
      for (const change of written.linked) {
        if (change.kind !== 'link' || change.link === undefined) continue
        revision ??= change.link.revision
        if (change.link.revision !== revision)
          return refuse('invalid', 'The spreadsheet revision changed. Preview the range again')
      }
    }
    const styled =
        style === undefined
          ? written.table
          : mapCells(written.table, (cell, y, x) =>
              y < range.top ||
              y > range.bottom ||
              x < range.left ||
              x > range.right ||
              (isCovered(cell) && style.fill === undefined)
                ? cell
                : withCellStyle(cell, style),
            ),
      next = style?.borders === undefined ? styled : withBorders(styled, range, style.borders)
    return (
      keepsLinks(deck, written.lost, input.linksMayGo, { linked: written.linked, later: context.later }) ??
      changes(deck, [...tableChanges(deck, place, next), ...written.lost, ...written.linked])
    )
  },
  example: { table: 'Slide 1/Table 3', cells: 'A1:B1', content: [['Year', 'EBITDA']], style: { text: { bold: true } } },
})
