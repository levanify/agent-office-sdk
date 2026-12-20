import { defineInverse, undoWith, type Inverse } from '@office/core'
import { exchange, swapped, type Exchange } from '../../changing/rotate-axes.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'

export const restoreAxes: Inverse<WorkbookReader, Workbook, 'restoreAxes', Exchange> = defineInverse<WorkbookReader, Workbook>()({
  ...exchange, name: 'restoreAxes',
  apply: (book, move) => undoWith(restoreAxes, swapped(book, move)),
})
