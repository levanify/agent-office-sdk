import { defineEdit } from '@office/core'
import { z } from 'zod'
import { create } from '../../model/record-change.ts'
import type { Base, BaseReader, Definition } from '../../model/records.ts'
import { scalarFieldInput } from '../../model/scalar.ts'
import { resolveTable, createTable as fullTable } from '../records/create-table.ts'
import { recordChange } from '../undo/restore-record.ts'

export const scalarFields = (definition: Definition) =>
  definition.fields.every((field) => scalarFieldInput.safeParse(field).success)
export const createTable = defineEdit<BaseReader, Base>()({
  ...recordChange,
  name: 'createTable',
  role: fullTable.role,
  says: 'Create a flat table. Use calendar dates, exact decimals, currency, option IDs, bounded ratings and nullable flags',
  input: z.strictObject({ label: z.string(), fields: z.array(scalarFieldInput).min(1).readonly() }),
  stored: create.describe('A flat scalar table').refine(({ definition }) => scalarFields(definition)),
  example: {
    label: 'Ledger',
    fields: [{ id: 'f_1', label: 'Amount', kind: 'currency', currency: 'SGD', precision: 2, required: true }],
  },
  resolve: (_state, input, context) => resolveTable(_state, input, context),
})
