import { defineEdit, refuse } from '@office/core'
import { z } from 'zod'
import { missing, patch } from '../../model/record-change.ts'
import { recordId, tableId, type Base, type BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const setField = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'setField', role: 'editor', says: 'Set or clear one field on a record', stored: patch,
  input: z.strictObject({ table: z.string(), record: z.string(), field: z.string(), display: z.string().max(32767).nullable() }),
  example: { table: 't_1', record: 'r_1', field: 'f_1', display: 'work@example.org' },
  resolve: (state, input) => {
    const table = tableId.safeParse(input.table), id = recordId.safeParse(input.record)
    if (!table.success || !id.success) return refuse('invalid', 'Supply valid table and record IDs')
    const cell = state.tables.get(table.data)?.rows.get(id.data)?.values.find(v => v.field === input.field)
    if (cell === undefined) return missing()
    const result = patch.safeParse({ kind: 'patch', table: table.data, id: id.data, field: cell.field, before: cell.display, after: input.display })
    return result.success ? result.data : refuse('invalid', 'Supply well-formed field text')
  },
})
