import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { rowsOf } from '../../model/table-cells.ts'
import { withoutRows } from '../../model/table-shape.ts'
import { tableAt, tableChanges } from '../../model/table-edit.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const deleteTableRows = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'deleteTableRows',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Deletes rows of a table',
  input: z.strictObject({ table: At, rows: z.array(z.int().min(1)).min(1).max(500).describe('Their numbers, from 1') }),
  resolve: (deck, input) => {
    const place = tableAt(deck, input.table),
      gone = new Set(input.rows.map((n) => n - 1))
    if (isRefusal(place)) return place
    if (gone.size !== input.rows.length) return refuse('invalid', 'Name each table row only once')
    const now = rowsOf(place.table).length
    if (input.rows.some((n) => n > now)) return refuse('invalid', `That table has ${now} rows`)
    return gone.size === now
      ? refuse('invalid', 'That would remove every row. Delete the table instead')
      : changes(deck, tableChanges(deck, place, withoutRows(place.table, gone)))
  },
  example: { table: 'Slide 1/Table 3', rows: [2] },
})
