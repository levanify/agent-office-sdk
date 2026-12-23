import { defineInverse, refuse, undoWith, type Inverse, type Undo } from '@office/core'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { Recording } from '../../changing/recording.ts'
import { whyNotBack } from '../../changing/step-checks.ts'
import { stepTouches } from '../../changing/step-touches.ts'
import { Steps } from '../../changing/step.ts'
import { takeBack } from '../../changing/take-back.ts'

export const putBack: Inverse<WorkbookReader, Workbook, 'putBack', Steps> = defineInverse<WorkbookReader, Workbook>()({
  name: 'putBack',
  version: 1,
  stored: Steps,
  refuses: ['deleted', 'exists', 'not_allowed'],
  check: (book, stored) => {
    const why = whyNotBack(book, stored)
    return why === undefined ? undefined : refuse(why.reason, why.message)
  },
  touches: (book, { steps }) => stepTouches(book, steps),
  apply: (book, { steps, origin }) =>
    undoable(
      book,
      (to) => {
        takeBack(to, steps)
      },
      { exact: true, origin },
    ),
})
export function undoable(
  book: Workbook,
  change: (to: Recording) => void,
  { exact = false, origin }: { readonly exact?: boolean; readonly origin?: Steps['origin'] } = {},
): Undo<Workbook> {
  const to = new Recording(book, exact)
  change(to)
  return undoWith(putBack, { steps: to.steps(), ...(origin === undefined ? {} : { origin }) })
}
