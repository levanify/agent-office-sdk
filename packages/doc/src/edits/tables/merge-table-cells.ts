import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { describeCell } from '../../model/cell-span.ts'
import { readBlockId } from '../../model/ids.ts'
import { Making } from '../../model/making.ts'
import { areaNamed, mergedCells, splitCells, tableAt } from '../../model/table-changes.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const mergeTableCells = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'mergeTableCells',
  says: 'Merges cells of a table into one, with all their text, or splits a merged cell again',
  input: taking({
    table: At,
    cells: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(50)).annotate({
      description: 'Such as A1:C1',
    }),
    merge: Schema.Boolean.annotate({ description: 'false splits them' }),
  }),
  resolve: (doc, input, context) => {
    const at = tableAt(doc, input.table),
      making = new Making(doc, context)
    if (isRefusal(at)) return at
    const retained = input.merge ? undefined : readBlockId(input.cells)
    const cell = retained === undefined ? undefined : describeCell(doc, retained)
    if (retained !== undefined && cell?.table !== at.id)
      return refuse('invalid', 'Choose a merged cell in the specified table')
    const area = areaNamed(at.element, cell?.anchor ?? input.cells)
    if (isRefusal(area)) return area
    const next = input.merge ? mergedCells(at.element, area, making.block) : splitCells(at.element, area, making.block)
    return isRefusal(next) ? next : making.steps(insteadOf(doc, [next]))
  },
  example: { table: 'table 1', cells: 'A1:B1', merge: true },
})
