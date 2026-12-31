import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { numberAt } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toPoints } from '../../model/ids.ts'
import { gridOf, rowsOf } from '../../model/table-cells.ts'
import { withInsertedColumns } from '../../model/table-shape.ts'
import { tableAt, tableChanges, Texts, widthOf, writtenCells } from '../../model/table-edit.ts'
import { positionIn } from '../../model/position.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const insertTableColumns = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'insertTableColumns',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Insert columns styled like the previous one. Shrink all if needed to fit.',
  input: taking({
    table: At,
    before: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
      description: 'Next column number. Use last + 1 to append.',
    }),
    count: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(75))),
    content: Schema.optional(Texts),
  }),
  resolve: (deck, input, context) => {
    const place = tableAt(deck, input.table)
    if (isRefusal(place)) return place
    const grid = gridOf(place.table),
      count = input.count ?? Math.max(1, ...(input.content ?? []).map((r) => r.length)),
      before = input.before - 1
    if (before > grid.length) return refuse('invalid', `That table has ${grid.length} columns`)
    if (grid.length + count > 75) return refuse('invalid', 'A table has at most 75 columns')
    const x = positionIn({ shapes: [place.shape.element], type: undefined })?.x ?? 0,
      width = toPoints(numberAt(grid[Math.max(0, before - 1)], 'w') ?? 914_400)
    const table = withInsertedColumns(
      place.table,
      before,
      count,
      x + widthOf(place.table) + width * count > deck.size.width ? 'squeeze' : 'grow',
      context,
    )
    if (input.content === undefined) return changes(deck, tableChanges(deck, place, table))
    const written = writtenCells(
      deck,
      { ...place, table },
      { top: 0, bottom: rowsOf(table).length - 1, left: before, right: before + count - 1 },
      input.content,
      context,
    )
    return isRefusal(written)
      ? written
      : changes(deck, [...tableChanges(deck, place, written.table), ...written.linked])
  },
  example: { table: 'Slide 1/Table 3', before: 2, content: [['Margin'], ['18%']] },
})
