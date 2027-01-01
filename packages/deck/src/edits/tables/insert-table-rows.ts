import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { gridOf, rowsOf } from '../../model/table-cells.ts'
import { withInsertedRows } from '../../model/table-shape.ts'
import { tableAt, tableChanges, Texts, writtenCells } from '../../model/table-edit.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const insertTableRows = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'insertTableRows',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Insert rows styled like the row above.',
  input: taking({
    table: At,
    before: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
      description: 'Next row number. Use last + 1 to append.',
    }),
    count: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(500))),
    content: Schema.optional(Texts),
  }),
  resolve: (deck, input, context) => {
    const place = tableAt(deck, input.table)
    if (isRefusal(place)) return place
    const now = rowsOf(place.table).length,
      count = input.count ?? Math.max(1, input.content?.length ?? 0)
    if (input.before > now + 1) return refuse('invalid', `That table has ${now} rows`)
    const table = withInsertedRows(place.table, input.before - 1, count, context)
    if (input.content === undefined) return changes(deck, tableChanges(deck, place, table))
    const written = writtenCells(
      deck,
      { ...place, table },
      { top: input.before - 1, bottom: input.before - 2 + count, left: 0, right: gridOf(table).length - 1 },
      input.content,
      context,
    )
    return isRefusal(written)
      ? written
      : changes(deck, [...tableChanges(deck, place, written.table), ...written.linked])
  },
  example: { table: 'Slide 1/Table 3', before: 2, content: [['2025', '98']] },
})
