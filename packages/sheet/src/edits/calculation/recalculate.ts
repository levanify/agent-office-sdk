import { taking, defineEdit, placeFrom, record } from '@office/core'
import { Schema } from 'effect'
import { seedValue } from '../../model/random-seed.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const recalculate = defineEdit<WorkbookReader, Workbook>()({
  name: 'recalculate',
  version: 1,
  role: 'editor',
  says: 'Calculate for this moment, which moves TODAY and NOW. With random, RAND and the like draw new numbers too',
  input: taking({ random: Schema.optional(Schema.Boolean) }),
  stored: record({ random: Schema.Boolean }),
  refuses: [],
  resolve: (_book, { random = false }) => ({ random }),
  check: () => undefined,
  touches: () => [{ writes: placeFrom('calculation/moment'), what: 'content' }],
  apply: (book, { random }) =>
    undoable(book, (to) => {
      book.askFresh('day')
      if (random) to.calculation({ ...book.calculation, random: seedValue(book.calculation.random + 1) })
    }),
  example: { random: true },
})
