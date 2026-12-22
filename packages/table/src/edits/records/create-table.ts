import { defineEdit, refuse, type Context } from '@office/core'
import { z } from 'zod'
import { fieldInput } from '../../model/contact.ts'
import { create } from '../../model/record-change.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

const tableInput = z.strictObject({ label: z.string(), fields: z.array(fieldInput).min(1).readonly() })
export function resolveTable(_state: BaseReader, input: z.output<typeof tableInput>, context: Context) {
  const id = 't_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '')
  const result = create.safeParse({ kind: 'create', definition: { ...input, id } })
  return result.success ? result.data : refuse('invalid', 'Use a valid table label and unique field IDs')
}
export const createTable = defineEdit<BaseReader, Base>()({
  ...recordChange,
  name: 'createTable',
  role: 'editor',
  says: 'Create a table with stable field IDs',
  stored: create,
  input: tableInput,
  example: { label: 'Contacts', fields: [{ id: 'f_1', kind: 'email', label: 'Work', required: true }] },
  resolve: resolveTable,
})
