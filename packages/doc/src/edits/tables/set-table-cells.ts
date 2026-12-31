import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { writtenInto } from '../../model/cell-writing.ts'
import { linksReplaced } from '../../model/cited-again.ts'
import { CellInput, CellLook } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { areaNamed, tableAt } from '../../model/table-changes.ts'
import { allSeats } from '../../model/table-grid.ts'
import { tableField } from '../../model/table-values.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const setTableCells = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setTableCells',
  says: 'Writes into cells of a table, or changes how they look: text, fill, borders and alignment',
  input: taking({
    expression: Schema.optional(
      Schema.NullOr(Schema.String.check(Schema.isMinLength(2), Schema.isMaxLength(256))).annotate({
        description:
          'For one cell use =SUM(ABOVE), =AVERAGE(B2:B4), =B2-C2 or arithmetic with COUNT, MIN, MAX and PRODUCT. Directions ABOVE, BELOW, LEFT and RIGHT use the same table. Send null to keep only the result. Send separately from content and style.',
      }),
    ),
    table: At,
    cells: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(50)).annotate({
      description: 'B2, A1:C3 or all',
    }),
    content: Schema.optional(
      Schema.Array(Schema.Array(CellInput).check(Schema.isMaxLength(63))).check(
        Schema.isMinLength(1),
        Schema.isMaxLength(5_000),
      ),
    ),
    style: Schema.optional(CellLook),
    linksMayGo: Schema.optional(Schema.Boolean),
  }),
  resolve: (doc, input, context) => {
    const at = tableAt(doc, input.table)
    if (isRefusal(at)) return at
    const area = areaNamed(at.element, input.cells),
      making = new Making(doc, context, doc.storyOf(at.id)?.path)
    if (isRefusal(area)) return area
    if (input.expression !== undefined) {
      if (input.content !== undefined || input.style !== undefined || input.linksMayGo !== undefined)
        return refuse('invalid', 'Set the formula separately from content or style')
      const next = tableField(doc, at.element, area, input.expression)
      return isRefusal(next) ? next : making.steps(insteadOf(doc, [next]))
    }
    if (input.content === undefined && input.style === undefined)
      return refuse('invalid', 'Say what should change: content or style')
    const next = writtenInto(making, at.element, area, input.content, input.style)
    if (isRefusal(next)) return next
    const before = allSeats(at.element)
        .flat()
        .map((s) => s.cell),
      after = allSeats(next)
        .flat()
        .map((s) => s.cell),
      lost = linksReplaced(doc, {
        before: [at.element],
        after: [next],
        linksMayGo: input.linksMayGo,
        later: context.later,
      })
    return isRefusal(lost)
      ? lost
      : making.steps([
          ...insteadOf(
            doc,
            after.filter((cell, i) => cell !== before[i]),
          ),
          ...lost,
        ])
  },
  example: {
    table: 'table 1',
    cells: 'A1:B1',
    content: [['Year', 'EBITDA']],
    style: { style: { bold: true }, fill: { theme: 'light2' } },
  },
})
