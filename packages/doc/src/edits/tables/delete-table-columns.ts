import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { tableAt, withoutColumns } from '../../model/table-changes.ts'
import { columnCount } from '../../model/table-grid.ts'
import { At, insteadOf, keepsLinks, lostLinks } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const deleteTableColumns = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'deleteTableColumns',
  says: 'Deletes columns of a table. The others keep their width',
  input: taking({
    table: At,
    columns: Schema.Array(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)))
      .check(Schema.isMinLength(1), Schema.isMaxLength(63))
      .annotate({ description: 'Their numbers, from 1' }),
    linksMayGo: Schema.optional(Schema.Boolean),
  }),
  resolve: (doc, input, context) => {
    const at = tableAt(doc, input.table),
      gone = new Set(input.columns.map((n) => n - 1)),
      making = new Making(doc, context)
    if (isRefusal(at)) return at
    if (gone.size !== input.columns.length) return refuse('invalid', 'Name each table column only once')
    const now = columnCount(at.element)
    if (input.columns.some((n) => n > now)) return refuse('invalid', `That table has ${now} columns`)
    if (gone.size === now) return refuse('invalid', 'That would remove every column. Delete the table instead')
    const next = withoutColumns(at.element, gone, making.block),
      lost = lostLinks(doc, [at.element], [next])
    return keepsLinks(lost, input.linksMayGo) ?? making.steps([...insteadOf(doc, [next]), ...lost])
  },
  example: { table: 'table 1', columns: [2] },
})
