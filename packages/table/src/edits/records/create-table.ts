import { defineEdit, refuse } from '@office/core'
import { z } from 'zod'
import { fieldInput } from '../../model/contact.ts'
import { create } from '../../model/record-change.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const createTable = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'createTable', role: 'editor', says: 'Create a table with stable field IDs', stored: create,
  input: z.strictObject({ label: z.string(), fields: z.array(fieldInput).min(1).readonly() }),
  example: { label: 'Contacts', fields: [{ id: 'f_1', kind: 'email', label: 'Work', required: true }] },
  resolve: (_state, input, context) => {
    const id = 't_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '')
    const result = create.safeParse({ kind: 'create', definition: { ...input, id } })
    return result.success ? result.data : refuse('invalid', 'Use a valid table label and unique field IDs')
  },
})
