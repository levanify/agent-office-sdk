import { taking, defineEdit, isRefusal, record } from '@office/core'
import { Schema } from 'effect'
import { filledWith } from '../../changing/filled.ts'
import { LinksMayGo, OldIsFine, RangeAddress } from '../../changing/inputs.ts'
import { mayGo } from '../../changing/cited-again.ts'
import { paste, Pasted } from '../../changing/paste.ts'
import { pasteCheck, pasteTouches } from '../../changing/pasting.ts'
import { locate } from '../../changing/where.ts'
import { pasteReasons } from '../../changing/writing.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const fillCells = defineEdit<WorkbookReader, Workbook>()({
  name: 'fillCells',
  version: 1,
  role: 'editor',
  says: 'Fill a range from its first row or column. Formulas shift, and a series goes on',
  input: taking({
    range: RangeAddress.annotate({
      description: 'The cells to fill from together with the cells to fill, such as Revenue!C3:C20',
    }),
    direction: Schema.Literals(['down', 'right', 'up', 'left']),
    mode: Schema.optional(
      Schema.Literals(['copy', 'series']).annotate({
        description:
          'copy repeats what is there, and is the default. series goes on counting: numbers, dates, months, Q1',
      }),
    ),
    from: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
        description: 'How many rows or columns to fill from, when it is not clear',
      }),
    ),
    linksMayGo: LinksMayGo,
    oldIsFine: OldIsFine,
  }),
  stored: record({ pasted: Pasted, oldIsFine: Schema.optional(Schema.Boolean) }),
  refuses: pasteReasons,
  resolve: (book, { range, direction, mode = 'copy', from, linksMayGo, oldIsFine }, { later }) => {
    const found = locate(book, range)
    if (isRefusal(found)) return found
    const pasted = filledWith(book, found.sheet, found.box, direction, mode, from, later)
    return isRefusal(pasted)
      ? pasted
      : {
          pasted: { ...pasted, ...mayGo(book, linksMayGo, [found], later) },
          ...(oldIsFine === true ? { oldIsFine } : {}),
        }
  },
  check: (book, { pasted, oldIsFine }) => pasteCheck(book, pasted, oldIsFine),
  touches: (book, { pasted }) => pasteTouches(book, pasted),
  apply: (book, { pasted }) =>
    undoable(book, (to) => {
      paste(to, pasted)
    }),
  example: { range: 'Revenue!B12:D12', direction: 'right' },
})
