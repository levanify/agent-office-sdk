import { defineEdit, listOf, record, refuse } from '@office/core'
import { z } from 'zod'
import { formId, questionInput } from '../../model/form.ts'
import { missing, revise } from '../../model/record-change.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const reviseForm = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'reviseForm', role: 'editor', says: 'Replace a form label and its ordered conditional questions',
  stored: revise, input: record({ form: z.string(), version: z.int().positive(), label: z.string(), questions: listOf(questionInput) }),
  example: { form: 'm_1', version: 1, label: 'Contact', questions: [{ field: 'f_1', required: true }] },
  resolve: (state, { form, version, label, questions }) => {
    const key = formId.safeParse(form)
    if (!key.success) return refuse('invalid', 'Supply a valid form ID')
    const before = state.forms.get(key.data)
    if (before === undefined) return missing()
    if (before.version !== version) return refuse('changed_since', 'Read the current form version')
    const after = { ...before, label, questions, version: version + 1 }
    const result = revise.safeParse({ kind: 'reviseForm', before, after })
    return result.success ? result.data : refuse('invalid', 'Supply a valid form label and ordered questions')
  },
})
