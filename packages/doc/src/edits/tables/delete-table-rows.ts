import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { rowsOf } from '../../model/flow.ts'
import { Making } from '../../model/making.ts'
import { tableAt, withoutRows } from '../../model/table-changes.ts'
import { rowsTaken } from '../../model/table-steps.ts'
import { At, keepsLinks, lostLinks } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const deleteTableRows = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'deleteTableRows',
  says: 'Deletes rows of a table. A merged cell that reaches further keeps its text',
  input: z.strictObject({
    table: At,
    rows: z.array(z.int().min(1)).min(1).max(5_000).describe('Their numbers, from 1'),
    linksMayGo: z.boolean().optional(),
  }),
  resolve: (doc, input, context) => {
    const at = tableAt(doc, input.table),
      gone = new Set(input.rows.map((n) => n - 1))
    if (isRefusal(at)) return at
    if (gone.size !== input.rows.length) return refuse('invalid', 'Name each table row only once')
    const now = rowsOf(at.element).length
    if (input.rows.some((n) => n > now)) return refuse('invalid', `That table has ${now} rows`)
    if (gone.size === now) return refuse('invalid', 'That would remove every row. Delete the table instead')
    const next = withoutRows(at.element, gone),
      lost = lostLinks(doc, [at.element], [next])
    return keepsLinks(lost, input.linksMayGo) ?? new Making(doc, context).steps([...rowsTaken(doc, at, next), ...lost])
  },
  example: { table: 'table 1', rows: [2] },
})
