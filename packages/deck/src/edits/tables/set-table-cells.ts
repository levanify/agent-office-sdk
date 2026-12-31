import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { sourceCheck, tableContent, TableSource } from '../../model/table-source.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { isCovered, mapCells, rangeNamed } from '../../model/table-cells.ts'
import { withBorders } from '../../model/table-borders.ts'
import { CellStyleInput, tableAt, tableChanges, Texts, withCellStyle, writtenCells } from '../../model/table-edit.ts'
import { At, changes, keepsLinks } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setTableCells = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setTableCells',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Write or style cells, or link a sheet range.',
  input: taking({
    table: At,
    cells: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(50)).annotate({
      description: 'B2, A1:C3 or all',
    }),
    content: Schema.optional(Texts),
    source: Schema.optional(TableSource),
    style: Schema.optional(CellStyleInput),
    linksMayGo: Schema.optional(Schema.Boolean),
  }),
  resolve: (deck, input, context) => {
    const place = tableAt(deck, input.table),
      { style } = input
    if (isRefusal(place)) return place
    const range = rangeNamed(place.table, input.cells)
    if (isRefusal(range)) return range
    const content = tableContent(input, range.bottom - range.top + 1, range.right - range.left + 1)
    if (content !== undefined && isRefusal(content)) return content
    if (content === undefined && style === undefined) return refuse('invalid', 'Give content, source or style')
    const written =
      content === undefined
        ? { table: place.table, lost: [], linked: [] }
        : writtenCells(deck, place, range, content, context)
    if (isRefusal(written)) return written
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
      sourceCheck(input.source, written.linked) ??
      keepsLinks(deck, written.lost, input.linksMayGo, { linked: written.linked, later: context.later }) ??
      changes(deck, [...tableChanges(deck, place, next), ...written.lost, ...written.linked])
    )
  },
  example: { table: 'Slide 1/Table 3', cells: 'A1:B1', content: [['Year', 'EBITDA']], style: { text: { bold: true } } },
})
