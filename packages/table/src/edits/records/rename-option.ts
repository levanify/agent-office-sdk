import { defineEdit, refuse } from '@office/core'
import { z } from 'zod'
import { missing, rename } from '../../model/record-change.ts'
import { tableId, type Base, type BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const renameOption = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'renameOption', role: 'editor', says: 'Rename a choice without changing stored selections', stored: rename,
  input: z.strictObject({ table: z.string(), field: z.string(), option: z.string(), label: z.string() }),
  example: { table: 't_1', field: 'f_1', option: 'o_1', label: 'Review' },
  resolve: (state, input) => {
    const id = tableId.safeParse(input.table)
    if (!id.success) return refuse('invalid', 'Supply a table ID')
    const field = state.tables.get(id.data)?.definition.fields.find(f => f.id === input.field)
    if (field?.kind !== 'choice') return missing()
    const option = field.options.find(o => o.id === input.option)
    if (option === undefined) return missing()
    const result = rename.safeParse({ kind: 'renameOption', table: id.data, field: field.id, option: option.id, before: option.label, after: input.label })
    return result.success ? result.data : refuse('invalid', 'Use a nonblank label up to 256 characters')
  },
})
