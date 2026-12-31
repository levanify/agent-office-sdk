import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { writtenInto } from '../../model/cell-writing.ts'
import { CellInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { rowsOf } from '../../model/flow.ts'
import { Making } from '../../model/making.ts'
import { linesAsked, withSharedLines } from '../../model/shared-lines.ts'
import { mapRows, newRows, tableAt } from '../../model/table-changes.ts'
import { allSeats, columnCount } from '../../model/table-grid.ts'
import { onlyRows, rowsPut, withRowsAt } from '../../model/table-steps.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const insertTableRows = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'insertTableRows',
  says: 'Inserts rows into a table. They look like the row above. A merged cell that they cross grows',
  input: taking({
    table: At,
    before: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
      description: 'The number of the row that comes after them. One more than the last row adds at the end',
    }),
    count: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(5_000))),
    content: Schema.optional(
      Schema.Array(Schema.Array(CellInput).check(Schema.isMaxLength(63))).check(
        Schema.isMinLength(1),
        Schema.isMaxLength(5_000),
      ),
    ),
  }),
  resolve: (doc, input, context) => {
    const at = tableAt(doc, input.table)
    if (isRefusal(at)) return at
    const now = rowsOf(at.element).length,
      count = Math.max(input.count ?? 1, input.content?.length ?? 0),
      making = new Making(doc, context, doc.storyOf(at.id)?.path)
    if (input.before > now + 1) return refuse('invalid', `That table has ${now} rows`)
    if (now + count > 32_767) return refuse('invalid', 'Word allows at most 32,767 rows in a table')
    const tooMany = making.cells(count * columnCount(at.element))
    if (tooMany !== undefined) return tooMany
    const rows = newRows(at.element, input.before - 1, count, making.block)
    if (input.content === undefined) return making.steps(rowsPut(doc, at, input.before - 1, rows))
    const written = writtenInto(
      making,
      onlyRows(at.element, rows),
      { top: 0, bottom: count - 1, left: 0, right: columnCount(at.element) - 1 },
      input.content,
      undefined,
      input.before - 1,
    )
    if (isRefusal(written)) return written
    const first = input.before - 1,
      area = { top: first, bottom: first + count - 1, left: 0, right: columnCount(at.element) - 1 },
      isNew = (row: number): boolean => row >= area.top && row <= area.bottom
    const whole = withSharedLines(
        withRowsAt(at.element, first, rowsOf(written)),
        linesAsked(area, input.content, undefined),
        making.theme,
      ),
      before = new Set(
        allSeats(at.element)
          .flat()
          .map((s) => s.cell),
      )
    const around = mapRows(whole, (row, r) => (isNew(r) ? [] : [row])),
      changed = allSeats(around)
        .flat()
        .flatMap((s) => (before.has(s.cell) ? [] : [s.cell]))
    return making.steps([
      ...insteadOf(doc, changed),
      ...rowsPut(
        doc,
        { ...at, element: around },
        first,
        rowsOf(whole).filter((_, r) => isNew(r)),
      ),
    ])
  },
  example: { table: 'table 1', before: 2, content: [['2024', '98']] },
})
