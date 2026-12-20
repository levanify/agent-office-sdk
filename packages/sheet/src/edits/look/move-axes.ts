import { defineEdit, undoWith } from '@office/core'
import { z } from 'zod'
import { RangeAddress } from '../../changing/inputs.ts'
import { exchange, ordered, swapped } from '../../changing/rotate-axes.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { restoreAxes } from '../undo/restore-axes.ts'

export const moveAxes = defineEdit<WorkbookReader, Workbook>()({
  ...exchange, name: 'moveAxes', role: 'editor',
  says: 'Move entire rows or columns before another row or column on the same sheet. Cell identities and references travel with them.',
  input: z.strictObject({ range: RangeAddress, before: RangeAddress }),
  resolve: (book, { range, before }) => ordered(book, range, before),
  apply: (book, move) => undoWith(restoreAxes, swapped(book, move)),
  example: { range: 'Revenue!B:B', before: 'Revenue!D:D' },
})
