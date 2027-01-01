import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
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
  says: 'Delete table rows.',
  input: taking({
    table: At,
    rows: Schema.Array(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)))
      .check(Schema.isMinLength(1), Schema.isMaxLength(500))
      .annotate({ description: 'Their numbers, from 1' }),
  }),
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
