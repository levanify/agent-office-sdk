import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import { add, missing } from '../../model/record-change.ts'
import { tableId, type Base, type BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const addRecord = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'addRecord', role: 'editor', says: 'Add a record with values keyed by field ID', stored: add,
  input: z.strictObject({ table: z.string(), values: z.array(z.strictObject({ field: z.string(), display: z.string().nullable() })).readonly() }),
  example: { table: 't_1', values: [{ field: 'f_1', display: 'team@example.org' }] },
  resolve: (state, input, context) => {
    const key = tableId.safeParse(input.table)
    if (!key.success) return refuse('invalid', 'Supply a table ID')
    const table = state.tables.get(key.data)
    if (table === undefined) return missing()
    const cells = table.schema.row(input.values)
    if (isRefusal(cells)) return refuse('invalid', cells.message)
    const id = 'r_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '')
    const values = cells.map(({ field, display }) => ({ field, display }))
    const result = add.safeParse({ kind: 'add', table: key.data, row: { id, values } })
    return result.success ? result.data : refuse('invalid', 'Use a valid record identifier')
  },
})
