import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { isCovered, mapCells, rangeNamed } from '../../model/table-cells.ts'
import { withBorders } from '../../model/table-borders.ts'
import { CellStyleInput, tableAt, tableChanges, Texts, withCellStyle, writtenCells } from '../../model/table-edit.ts'
import { At, changes, keepsLinks } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setTableCells = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'setTableCells', role: 'editor', refuses: ['deleted'], says: 'Writes text into cells of a table, or changes how they look',
  input: z.strictObject({ table: At, cells: z.string().min(1).max(50).describe('B2, A1:C3 or all'), content: Texts.optional(), style: CellStyleInput.optional(), linksMayGo: z.boolean().optional() }),
  resolve: (deck, input, context) => {
    const place = tableAt(deck, input.table), { style } = input
    if (isRefusal(place)) return place
    const range = rangeNamed(place.table, input.cells)
    if (isRefusal(range)) return range
    if (input.content === undefined && style === undefined) return refuse('invalid', 'Say what should change: content or style')
    const written = input.content === undefined ? { table: place.table, lost: [], linked: [] } : writtenCells(deck, place, range, input.content, context)
    if (isRefusal(written)) return written
    const styled = style === undefined ? written.table : mapCells(written.table, (cell, y, x) => (y < range.top || y > range.bottom || x < range.left || x > range.right || (isCovered(cell) && style.fill === undefined) ? cell : withCellStyle(cell, style))), next = style?.borders === undefined ? styled : withBorders(styled, range, style.borders)
    return keepsLinks(deck, written.lost, input.linksMayGo, { linked: written.linked, later: context.later }) ?? changes(deck, [...tableChanges(deck, place, next), ...written.lost, ...written.linked])
  },
  example: { table: 'Slide 1/Table 3', cells: 'A1:B1', content: [['Year', 'EBITDA']], style: { text: { bold: true } } },
})
