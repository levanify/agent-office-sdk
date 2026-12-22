import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { gridOf } from '../../model/table-cells.ts'
import { withoutColumns } from '../../model/table-shape.ts'
import { tableAt, tableChanges } from '../../model/table-edit.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const deleteTableColumns = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'deleteTableColumns',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Deletes columns of a table. The others keep their width',
  input: z.strictObject({
    table: At,
    columns: z.array(z.int().min(1)).min(1).max(75).describe('Their numbers, from 1'),
  }),
  resolve: (deck, input) => {
    const place = tableAt(deck, input.table),
      gone = new Set(input.columns.map((n) => n - 1))
    if (isRefusal(place)) return place
    if (gone.size !== input.columns.length) return refuse('invalid', 'Name each table column only once')
    const now = gridOf(place.table).length
    if (input.columns.some((n) => n > now)) return refuse('invalid', `That table has ${now} columns`)
    return gone.size === now
      ? refuse('invalid', 'That would remove every column. Delete the table instead')
      : changes(deck, tableChanges(deck, place, withoutColumns(place.table, gone)))
  },
  example: { table: 'Slide 1/Table 3', columns: [2] },
})
