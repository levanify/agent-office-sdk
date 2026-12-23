import { defineEdit } from '@office/core'
import { z } from 'zod'
import { create } from '../../model/record-change.ts'
import type { Base, BaseReader, Definition } from '../../model/records.ts'
import { resolveTable, createTable as fullTable } from '../records/create-table.ts'
import { recordChange } from '../undo/restore-record.ts'

const kind = z.enum(['email', 'phone', 'url', 'text'])
const field = z.strictObject({ id: z.string(), kind, label: z.string(), required: z.boolean() })
export const contactFields = (definition: Definition) =>
  definition.fields.every((field) => kind.safeParse(field.kind).success)
export const createTable = defineEdit<BaseReader, Base>()({
  ...recordChange,
  name: 'createTable',
  role: fullTable.role,
  says: fullTable.says,
  input: z.strictObject({ label: z.string(), fields: z.array(field).min(1).readonly() }),
  stored: create.describe('A table of flat contact fields').refine(({ definition }) => contactFields(definition)),
  example: { label: 'Contacts', fields: [{ id: 'f_1', kind: 'email', label: 'Work', required: true }] },
  resolve: (_state, input, context) => resolveTable(_state, input, context),
})
