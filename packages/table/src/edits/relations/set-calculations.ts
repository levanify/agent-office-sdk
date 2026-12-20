import { defineEdit, record, refuse } from '@office/core'
import { z } from 'zod'
import { columnInput, replacement } from '../../model/calculations.ts'
import { tableId, type Base, type BaseReader } from '../../model/records.ts'
import { calculationsChange } from '../undo/restore-calculations.ts'

export const setCalculations = defineEdit<BaseReader, Base>()({
  ...calculationsChange, name: 'setCalculations', role: 'editor', says: 'Replace a table’s ordered linked and calculated columns',
  stored: replacement, input: record({ table: z.string(), columns: z.array(columnInput).max(128).readonly() }),
  example: { table: 't_1', columns: [{ id: 'd_1', label: 'Tasks', kind: 'count', relation: 'l_1' }] },
  resolve: (state, { table, columns }) => {
    const key = tableId.safeParse(table)
    if (!key.success) return refuse('invalid', 'Supply a table ID')
    const before = state.calculations.get(key.data) ?? []
    const result = replacement.safeParse({ table, before, after: columns })
    return result.success ? result.data : refuse('invalid', 'Choose stable IDs and nonempty labels for calculated columns')
  },
})
