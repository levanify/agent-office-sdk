import { defineEdit, listOf, record, refuse } from '@office/core'
import { z } from 'zod'
import { questionInput } from '../../model/form.ts'
import { createIntake } from '../../model/record-change.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const createForm = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'createForm', role: 'editor', says: 'Create a versioned conditional form',
  stored: createIntake, input: record({ table: z.string(), label: z.string(), questions: listOf(questionInput) }),
  example: { table: 't_1', label: 'Contact', questions: [{ field: 'f_1', required: true }] },
  resolve: (_state, input, context) => {
    const id = 'm_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '')
    const result = createIntake.safeParse({ kind: 'createForm', spec: { id, version: 1, ...input } })
    return result.success ? result.data : refuse('invalid', 'Use a form label and valid question fields')
  },
})
