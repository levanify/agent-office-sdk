import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { rangeNamed } from '../../model/table-cells.ts'
import { mergedCells, splitCells } from '../../model/table-shape.ts'
import { tableAt, tableChanges } from '../../model/table-edit.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const mergeTableCells = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'mergeTableCells',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Merge cells retaining all text, or unmerge.',
  input: taking({
    table: At,
    cells: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(50)).annotate({
      description: 'Such as A1:C1',
    }),
    merge: Schema.Boolean.annotate({ description: 'false splits them' }),
  }),
  resolve: (deck, input) => {
    const place = tableAt(deck, input.table)
    if (isRefusal(place)) return place
    const range = rangeNamed(place.table, input.cells)
    if (isRefusal(range)) return range
    const next = input.merge ? mergedCells(place.table, range) : splitCells(place.table, range)
    return isRefusal(next) ? next : changes(deck, tableChanges(deck, place, next))
  },
  example: { table: 'Slide 1/Table 3', cells: 'A1:B1', merge: true },
})
