import { defineEdit, refuse } from '@office/core'
import { z } from 'zod'
import { missing, remove } from '../../model/record-change.ts'
import { recordId, tableId, type Base, type BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const deleteRecord = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'deleteRecord', role: 'editor', says: 'Remove a record by stable ID', stored: remove,
  input: z.strictObject({ table: z.string(), record: z.string() }),
  example: { table: 't_1', record: 'r_1' },
  resolve: (state, input) => {
    const table = tableId.safeParse(input.table), id = recordId.safeParse(input.record)
    if (!table.success || !id.success) return refuse('invalid', 'Supply valid table and record IDs')
    const row = state.tables.get(table.data)?.rows.get(id.data)
    return row === undefined ? missing() : remove.parse({ kind: 'delete', table: table.data, row })
  },
})
