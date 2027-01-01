import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { writtenInto } from '../../model/cell-writing.ts'
import { CellInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { rowsOf } from '../../model/flow.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { tableAt, widthsOf, withColumns } from '../../model/table-changes.ts'
import { columnCount } from '../../model/table-grid.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const insertTableColumns = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'insertTableColumns',
  says: 'Inserts columns into a table. They look like the column before them. If the table would be wider than the text, all columns become narrower',
  input: taking({
    table: At,
    before: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
      description: 'The number of the column that comes after them. One more than the last adds at the end',
    }),
    count: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(62))),
    content: Schema.optional(
      Schema.Array(Schema.Array(CellInput).check(Schema.isMaxLength(63))).check(
        Schema.isMinLength(1),
        Schema.isMaxLength(5_000),
      ),
    ).annotate({ description: 'Row by row, only the new cells' }),
  }),
  resolve: (doc, input, context) => {
    const at = tableAt(doc, input.table)
    if (isRefusal(at)) return at
    const now = columnCount(at.element),
      count = Math.max(input.count ?? 1, ...(input.content ?? []).map((r) => r.length)),
      before = input.before - 1,
      making = new Making(doc, context, doc.storyOf(at.id)?.path)
    if (before > now) return refuse('invalid', `That table has ${now} columns`)
    if (now + count > 63) return refuse('invalid', 'Word allows at most 63 columns in a table')
    const widths = widthsOf(at.element),
      sum = widths.reduce((a, b) => a + b, 0),
      like = widths[Math.max(0, before - 1)] ?? 0,
      all = [...widths.slice(0, before), ...Array.from({ length: count }, () => like), ...widths.slice(before)]
    const wide = sum + like * count,
      room = Math.max(sum, roomAt(doc, at.id).width),
      squeeze = wide > room ? room / wide : 1,
      table = withColumns(
        at.element,
        before,
        count,
        all.map((w) => w * squeeze),
        making.block,
      )
    if (input.content === undefined) return making.steps(insteadOf(doc, [table]))
    const written = writtenInto(
      making,
      table,
      { top: 0, bottom: rowsOf(table).length - 1, left: before, right: before + count - 1 },
      input.content,
      undefined,
    )
    return isRefusal(written) ? written : making.steps(insteadOf(doc, [written]))
  },
  example: { table: 'table 1', before: 2, content: [['Margin'], ['18%']] },
})
